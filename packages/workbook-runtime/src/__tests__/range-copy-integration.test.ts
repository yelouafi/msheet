import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";
const source = "sheet-1", target = "sheet-2";
const range = {start: {row: 0, col: 0}, end: {row: 0, col: 1}};
it("grows the destination for copied formulas and blank ranges with atomic history and failure", async () => {
  const runtime = createWorkbookRuntime({rows: 2, cols: 2}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: source, writes: [{row: 0, col: 0, input: "3"}, {row: 0, col: 1, input: "=A1*2"}]});
  const command = {kind: "range.copy" as const, sourceSheetId: source, targetSheetId: source, sourceRange: range, targetStart: {row: 10, col: 10}};
  const before = runtime.snapshot(), copied = await runtime.execute(command);
  if (copied.status !== "committed") throw new Error(`Expected grown copy: ${copied.status}`);
  expect(runtime.snapshot().document().sheets[source]).toMatchObject({gridRows: 11, gridCols: 12});
  expect(runtime.snapshot().cell(source, {row: 10, col: 11})).toMatchObject({input: "=K11*2", value: {kind: "number", value: 6}});
  await runtime.restore(copied.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
  expect(await runtime.execute({kind: "workbook.batch", commands: [command, {...command, targetSheetId: "missing"}]})).toMatchObject({status: "rejected"});
  expect(runtime.snapshot().document()).toEqual(before.document());
  expect(await runtime.execute({...command, targetStart: {row: Number.MAX_SAFE_INTEGER - 1, col: 0}})).toMatchObject({status: "rejected", code: "invalidRangeCopy"});
  expect(runtime.snapshot().document()).toEqual(before.document());
  expect((await runtime.execute({...command, sourceRange: {start: {row: 1, col: 0}, end: {row: 1, col: 1}}})).status).toBe("committed");
  expect(runtime.snapshot().document().sheets[source]).toMatchObject({gridRows: 11, gridCols: 12});
  expect(runtime.snapshot().cell(source, {row: 10, col: 10})).toBeUndefined();
});
it("retains cross-sheet formula and rule semantics through document reload", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 20}, () => {});
  expect((await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "sheet.create", name: "Target"},
    {kind: "cells.write", sheetId: source, writes: [{row: 0, col: 0, input: "3"}, {row: 0, col: 1, input: "=A1+Sheet1!$A$1"}]},
    {kind: "conditionalFormat.create", sheetId: source, definition: {ranges: [{start: range.end, end: range.end}], condition: {type: "formula", formula: "=B1>5"}, format: {bgColor: "#ff0000"}}},
    {kind: "dataValidation.create", sheetId: source, definition: {ranges: [{start: range.end, end: range.end}], allowBlank: false, invalidBehavior: "reject",
      condition: {kind: "customFormula", formula: "=B1>0", formulaAnchor: range.end}}},
  ]})).status).toBe("committed");
  expect((await runtime.execute({kind: "range.copy", sourceSheetId: source, sourceRange: range, targetSheetId: target, targetStart: {row: 3, col: 2}})).status).toBe("committed");
  expect(runtime.snapshot().cell(target, {row: 3, col: 3})).toMatchObject({input: "=C4+Sheet1!$A$1", value: {kind: "number", value: 6}});
  expect(runtime.snapshot().format(target, {row: 3, col: 3}).format?.bgColor).toEqual({hex: "#ff0000"});
  const document = JSON.parse(JSON.stringify(runtime.snapshot().document())), loaded = loadWorkbookRuntime(document, {}, () => {});
  if (loaded.status !== "loaded") throw new Error(loaded.message);
  expect(loaded.runtime.snapshot().document()).toEqual(runtime.snapshot().document());
  expect((await loaded.runtime.execute({kind: "cells.write", sheetId: target, writes: [{row: 3, col: 2, input: "10"}]})).status).toBe("committed");
  expect(loaded.runtime.snapshot().cell(target, {row: 3, col: 3})?.value).toEqual({kind: "number", value: 13});
  expect(loaded.runtime.snapshot().format(target, {row: 3, col: 3}).format?.bgColor).toEqual({hex: "#ff0000"});
  const before = loaded.runtime.snapshot();
  expect(await loaded.runtime.execute({kind: "cells.write", sheetId: target, writes: [{row: 3, col: 3, input: "-1"}]})).toMatchObject({status: "rejected", code: "dataValidation"});
  expect(loaded.runtime.snapshot()).toBe(before);
});
it("reconciles copied table headers and rewrites dependent formulas without changing column identities", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 20, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "cells.write", sheetId: source, writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "4"},
      {row: 0, col: 4, input: "Revenue"}, {row: 0, col: 5, input: "=SUM(Sales[Amount])"}]},
    {kind: "table.create", sheetId: source, name: "Sales", start: {row: 0, col: 0}, end: {row: 1, col: 0}},
  ]});
  const before = runtime.snapshot().document().tables["table-1"].columns[0].id;
  expect((await runtime.execute({kind: "range.copy", sourceSheetId: source, targetSheetId: source,
    sourceRange: {start: {row: 0, col: 4}, end: {row: 0, col: 4}}, targetStart: {row: 0, col: 0}})).status).toBe("committed");
  expect(runtime.snapshot().document().tables["table-1"].columns[0]).toMatchObject({id: before, name: "Revenue"});
  expect(runtime.snapshot().cell(source, {row: 0, col: 5})).toMatchObject({input: "=SUM(Sales[Revenue])", value: {kind: "number", value: 4}});
});
