import { expect, it } from "vitest";
import { FORMULA_FUNCTION_PACKS } from "@msheet/formula-packs-full-preset";
import { DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS } from "@msheet/core/protection";
import { createWorkbookRuntime } from "../index";
const sheetId = "sheet-1";
const range = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});

it("bounds range expansion and rejects nonlocal selections without publication", async () => {
  const runtime = createWorkbookRuntime({rows: 1000, cols: 1000, calculationLimits: {maxMaterializedCells: 10}}, () => {});
  const before = runtime.snapshot();
  expect(await runtime.execute({kind: "cells.clearContent", sheetId, ranges: [range(0, 0, 999, 999)]})).toMatchObject({status: "rejected", code: "calculationLimit"});
  expect(await runtime.execute({kind: "cells.clearContent", sheetId, ranges: [{...range(0, 0), sheet: "Sheet1"}]})).toMatchObject({status: "rejected", code: "invalidClearContent"});
  expect(runtime.snapshot()).toBe(before);
});

it("clears a union through merge anchors, retains metadata and restores exact history", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "50%"}, {row: 3, col: 0, input: "=A1+1"}]});
  await runtime.execute({kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {bold: true}}]});
  await runtime.execute({kind: "cells.annotate", sheetId, writes: [{row: 0, col: 0, note: {author: "", text: "retain"}}]});
  await runtime.execute({kind: "cells.merge", sheetId, range: range(0, 0, 1, 1), mode: "all", coveredContent: "reject"});
  const before = runtime.snapshot(), format = before.cell(sheetId, {row: 0, col: 0})?.format;
  const command = {kind: "cells.clearContent" as const, sheetId, ranges: [range(1, 1), range(0, 0)]};
  const result = await runtime.execute(command);
  expect(result.status).toBe("committed");
  expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})).toMatchObject({input: "", note: {author: "", text: "retain"}, format});
  expect(runtime.snapshot().cell(sheetId, {row: 3, col: 0})?.value).toEqual({kind: "number", value: 1});
  const after = runtime.snapshot().document();
  expect((await runtime.execute(command)).status).toBe("unchanged");
  if (result.status !== "committed") throw new Error("Expected clear");
  await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
  await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
});

it("rejects partial spills and clears whole footprints or anchors while retaining child formats", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "=SEQUENCE(3,1)"}]});
  await runtime.execute({kind: "cells.format", sheetId, writes: [{row: 1, col: 0, format: {italic: true}}]});
  const before = runtime.snapshot();
  for (const ranges of [[range(1, 0)], [range(0, 0, 1, 0)]]) {
    expect(await runtime.execute({kind: "cells.clearContent", sheetId, ranges})).toMatchObject({status: "rejected", code: "spillChildDestination", spill: {sheetId, coord: {row: 1, col: 0}, anchor: {row: 0, col: 0}, range: range(0, 0, 2, 0)}});
    expect(runtime.snapshot()).toBe(before);
  }
  for (const ranges of [[range(0, 0)], [range(0, 0), range(1, 0, 2, 0)]]) {
    const result = await runtime.execute({kind: "cells.clearContent", sheetId, ranges});
    expect(result.status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 0})).toMatchObject({format: {italic: true}});
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 0})?.spill).toBeUndefined();
    if (result.status === "committed") await runtime.restore(result.commit.history, "undo");
    expect(runtime.snapshot().document()).toEqual(before.document());
  }
});

it("validates blank writes, rejects protected empty cells and rolls back failed batches", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "TRUE"}]});
  await runtime.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [range(0, 0)], allowBlank: false, invalidBehavior: "reject", condition: {kind: "boolean"}}});
  const clear = {kind: "cells.clearContent" as const, sheetId, ranges: [range(0, 0)]};
  const before = runtime.snapshot();
  expect(await runtime.execute(clear)).toMatchObject({status: "rejected", code: "dataValidation"}); expect(runtime.snapshot()).toBe(before);
  expect((await runtime.execute({kind: "workbook.batch", commands: [clear, {kind: "dataValidation.remove", sheetId, ruleIds: ["rule-1"]}]})).status).toBe("committed");
  await runtime.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [range(0, 0)], allowBlank: false, invalidBehavior: "reject", condition: {kind: "boolean"}}});
  const alreadyEmpty = runtime.snapshot();
  expect(await runtime.execute(clear)).toMatchObject({status: "rejected", code: "dataValidation"});
  expect(runtime.snapshot()).toBe(alreadyEmpty);
  await runtime.execute({kind: "sheet.protect", sheetId, definition: {permissions: DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS}});
  const protectedVersion = runtime.snapshot();
  expect(await runtime.execute({...clear, ranges: [range(5, 5)]})).toMatchObject({status: "rejected", code: "worksheetProtected"});
  expect(await runtime.execute({...clear, ranges: [range(10, 0)]})).toMatchObject({status: "rejected", code: "invalidClearContent"});
  expect(runtime.snapshot()).toBe(protectedVersion);
});

it("rejects generated results before filtering empty authored targets", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "5"}]});
  expect((await runtime.execute({kind: "pivot.create", name: "Summary", sheetId, anchor: {row: 0, col: 4},
    source: {kind: "range", sheetId, range: range(0, 0, 1, 0), fieldIds: ["amount"], refreshPolicy: "manual"},
    definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]}})).status).toBe("committed");
  const before = runtime.snapshot();
  expect(await runtime.execute({kind: "cells.clearContent", sheetId, ranges: [range(1, 0), range(0, 4)]})).toMatchObject({status: "rejected", code: "pivotResultCell"});
  expect(runtime.snapshot()).toBe(before);
  expect((await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "cells.clearContent", sheetId, ranges: [range(1, 0)]}, {kind: "sheet.delete", sheetId: "missing"},
  ]})).status).toBe("rejected");
  expect(runtime.snapshot()).toBe(before);
});
