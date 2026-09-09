import {expect, it} from "vitest";
import {getNamedRangeStorageKey} from "@msheet/core/named-ranges";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";

const sheetId = "sheet-1", cell = {row: 0, col: 0};
const key = getNamedRangeStorageKey;
const num = (value: number) => ({kind: "number", value});

it("renames a global name atomically while retaining local shadowing and caller-dependent definitions", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  const commands: WorkbookCommand[] = [
    {kind: "sheet.create", name: "Local"},
    {kind: "name.setFormula", name: "Rate", sheetId, baseCell: cell, refersTo: "=2", comment: "tax"},
    {kind: "name.setFormula", name: "Rate", sheetId: "sheet-2", baseCell: cell, refersTo: "=7", scope: {kind: "worksheet", sheetId: "sheet-2"}},
    {kind: "name.setFormula", name: "Twice", sheetId, baseCell: cell, refersTo: "=Rate*2"},
    ...[sheetId, "sheet-2"].map(sheetId => ({kind: "cells.write" as const, sheetId, writes: [{...cell, input: "=Rate+Twice"}]})),
  ];
  for (const command of commands) expect((await runtime.execute(command)).status).toBe("committed");
  const before = runtime.snapshot(), document = before.document();
  let publications = 0;
  runtime.subscribe(() => publications++);
  const renamed = await runtime.execute({kind: "name.rename", name: "Rate", newName: "Tax"});
  expect(renamed.status).toBe("committed");
  if (renamed.status !== "committed") throw Error(JSON.stringify(renamed));
  const after = runtime.snapshot(), saved = after.document();
  expect(publications).toBe(1);
  expect(after.namedRanges[key("Tax")]).toMatchObject({name: "Tax", comment: "tax"});
  expect(after.namedRanges[key("Rate")]).toBeUndefined();
  expect(after.cell(sheetId, cell)).toMatchObject({input: "=Tax+Twice", value: num(6)});
  expect(after.cell("sheet-2", cell)).toMatchObject({input: "=Rate+Twice", value: num(21)});
  expect(after.definedNameValue(key("Twice"), sheetId, cell)).toEqual({kind: "scalar", value: num(4)});
  expect(after.definedNameValue(key("Twice"), "sheet-2", cell)).toEqual({kind: "scalar", value: num(14)});
  expect(before.document()).toEqual(document);
  const loaded = loadWorkbookRuntime(saved, {}, () => {});
  expect(loaded.status, JSON.stringify(loaded)).toBe("loaded");
  if (loaded.status === "loaded") {
    expect(loaded.runtime.snapshot().cell("sheet-2", cell)?.value).toEqual(num(21));
    expect(loaded.runtime.snapshot().document()).toEqual(saved);
    expect((await loaded.runtime.execute({kind: "sheet.rename", sheetId: "sheet-2", name: "Renamed local"})).status).toBe("committed");
    expect((await loaded.runtime.execute({kind: "name.rename", name: "Rate", newName: "LocalTax", scope: {kind: "worksheet", sheetId: "sheet-2"}})).status).toBe("committed");
    expect(loaded.runtime.snapshot().cell("sheet-2", cell)?.value).toEqual(num(21));
    expect((await loaded.runtime.execute({kind: "sheet.create", name: "New caller"})).status).toBe("committed");
    expect(loaded.runtime.snapshot().definedNameValue(key("Twice"), "sheet-3", cell)).toEqual({kind: "scalar", value: num(4)});
    expect(loadWorkbookRuntime(loaded.runtime.snapshot().document(), {}, () => {}).status).toBe("loaded");
  }
  expect((await runtime.restore(renamed.commit.history, "undo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(document);
  expect((await runtime.restore(renamed.commit.history, "redo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(saved);
});

it("renames only the requested local scope, qualified references and free names", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  const scope = {kind: "worksheet" as const, sheetId};
  for (const command of [
    {kind: "sheet.create", name: "Other"},
    {kind: "name.setFormula", name: "Rate", sheetId, baseCell: cell, refersTo: "=2"},
    {kind: "name.setFormula", name: "Rate", sheetId, baseCell: cell, refersTo: "=7", scope},
    {kind: "cells.write", sheetId, writes: [{...cell, input: "=Rate+LAMBDA(Rate,Rate)(3)"}]},
    {kind: "cells.write", sheetId: "sheet-2", writes: [{...cell, input: "=Rate+Sheet1!Rate"}]},
  ] satisfies WorkbookCommand[]) expect((await runtime.execute(command)).status).toBe("committed");
  expect((await runtime.execute({kind: "name.rename", name: "Rate", newName: "LocalTax", scope})).status).toBe("committed");
  expect(runtime.snapshot().cell(sheetId, cell), JSON.stringify(runtime.snapshot().cell(sheetId, cell))).toMatchObject({input: "=LocalTax+LAMBDA(Rate,Rate)(3)", value: num(10)});
  expect(runtime.snapshot().cell("sheet-2", cell)).toMatchObject({input: "=Rate+Sheet1!LocalTax", value: num(9)});
});

it("rejects missing and duplicate names without publication or partial batch effects", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  for (const name of ["Rate", "Taken"]) expect((await runtime.execute({kind: "name.setRange", name, sheetId, start: cell})).status).toBe("committed");
  expect((await runtime.execute({kind: "name.setRange", name: "Local", sheetId, start: cell, scope: {kind: "worksheet", sheetId}})).status).toBe("committed");
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input: "=Rate"}]});
  const before = runtime.snapshot();
  let publications = 0;
  runtime.subscribe(() => publications++);
  for (const [name, newName, code] of [["Missing", "Next", "missingName"], ["Rate", "Taken", "duplicateName"]]) {
    const outcome = await runtime.execute({kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId, writes: [{...cell, input: "99"}]}, {kind: "name.rename", name, newName},
    ]});
    expect(outcome).toMatchObject({status: "rejected", code});
    expect(runtime.snapshot()).toBe(before);
  }
  expect(publications).toBe(0);
});

it("rewrites hyperlinks and validation sources while preserving bound list history", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  for (const command of [
    {kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input: "5"}, {row: 0, col: 2, input: "=Choices"}]},
    {kind: "name.setRange", name: "Choices", sheetId, start: {row: 0, col: 1}},
    {kind: "cells.annotate", sheetId, writes: [{row: 0, col: 2, hyperlink: {kind: "namedRange", name: "Choices"}}]},
    {kind: "dataValidation.create", sheetId, definition: {ranges: [{start: cell, end: {row: 2, col: 0}}], allowBlank: false,
      invalidBehavior: "reject", condition: {kind: "list", source: {kind: "namedRange", name: "Choices"}}}},
    {kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "insert", index: 1, count: 1},
  ] satisfies WorkbookCommand[]) expect((await runtime.execute(command)).status).toBe("committed");
  const before = runtime.snapshot().document();
  const renamed = await runtime.execute({kind: "name.rename", name: "Choices", newName: "Options"});
  expect(renamed.status).toBe("committed");
  if (renamed.status !== "committed") throw Error(JSON.stringify(renamed));
  expect(runtime.snapshot().cell(sheetId, {row: 0, col: 2})).toMatchObject({input: "=Options", value: num(5), hyperlink: {kind: "namedRange", name: "Options"}});
  const after = runtime.snapshot().document();
  const loaded = loadWorkbookRuntime(after, {}, () => {});
  expect(loaded.status, JSON.stringify(loaded)).toBe("loaded");
  if (loaded.status === "loaded") {
    expect((await loaded.runtime.execute({kind: "cells.write", sheetId, writes: [{...cell, input: "5"}]})).status).toBe("committed");
    expect((await loaded.runtime.execute({kind: "cells.write", sheetId, writes: [{...cell, input: "8"}]})).status).toBe("rejected");
  }
  await runtime.restore(renamed.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
  await runtime.restore(renamed.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
});

it("keeps chart sources attached to the renamed global name and leaves local sources alone", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  for (const command of [
    {kind: "sheet.create", name: "Local"},
    {kind: "cells.write", sheetId, writes: [{...cell, input: "Value"}, {row: 1, col: 0, input: "5"}]},
    {kind: "name.setRange", name: "Sales", sheetId, start: cell, end: {row: 1, col: 0}},
    {kind: "name.setRange", name: "Sales", sheetId, start: cell, end: {row: 1, col: 0}, scope: {kind: "worksheet", sheetId: "sheet-2"}},
    ...[sheetId, "sheet-2"].map(sheetId => ({kind: "chart.create" as const, definition: {sheetId, name: "Chart", zIndex: 0,
      anchor: {cell: {row: 2, col: 2}, offsetX: 0, offsetY: 0, width: 200, height: 100},
      chart: {type: "column" as const, source: {kind: "namedRange" as const, name: "Sales", orientation: "columns" as const}}}})),
  ] satisfies WorkbookCommand[]) expect((await runtime.execute(command)).status).toBe("committed");
  const before = runtime.snapshot().chartData("object-1");
  expect((await runtime.execute({kind: "name.rename", name: "Sales", newName: "Revenue"})).status).toBe("committed");
  expect(runtime.snapshot().object("object-1")).toMatchObject({chart: {source: {name: "Revenue"}}});
  expect(runtime.snapshot().object("object-2")).toMatchObject({chart: {source: {name: "Sales"}}});
  expect(runtime.snapshot().chartData("object-1")?.series).toEqual(before?.series);
  expect(before).not.toBeNull();
});
