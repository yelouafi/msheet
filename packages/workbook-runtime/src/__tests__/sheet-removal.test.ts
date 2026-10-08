import { expect, it } from "vitest";
import { prepareSheetRemoval } from "../features/sheet-removal";
import { ownData } from "../internal/owned-data";
import type { NamedRange } from "@msheet/core/types";
const point = {row: 0, col: 0};
const base = ownData({sheetId: "data", sheets: { data: {id: "data", name: "Data"}, output: {id: "output", name: "Output"} },
  order: ["data", "output"], names: {}, tables: [], pivotSources: [], pivots: []});

it("plans permanent reference invalidation and preserves general name authoring bases", () => {
  const names = ownData<Record<string, NamedRange>>({
    RANGE: {name: "Range", sheetId: "data", start: point, end: point},
    LOCAL: {name: "Local", sheetId: "data", start: point, end: point, scope: {kind: "worksheet", sheetId: "data"}},
    CONSTANT: {name: "Constant", sheetId: "data", start: point, end: point, baseCell: point, refersTo: "=7"},
    FORMULA: {name: "Formula", sheetId: "output", start: point, end: point, refersTo: '=data!A1+"Data!A1"'},
    UNCHANGED: {name: "Unchanged", sheetId: "output", start: point, end: point},
  });
  const result = prepareSheetRemoval({...base, names});
  if (result.status !== "prepared") throw Error("Expected removal plan");
  expect(result.order).toEqual(["output"]);
  expect(result.names.RANGE).toMatchObject({sheetId: "data", referenceError: "#REF!"});
  expect(result.names.LOCAL).toBeUndefined();
  expect(result.names.CONSTANT).toMatchObject({sheetId: "output", refersTo: "=7", baseCell: point});
  expect(result.names.FORMULA.refersTo).toBe('=#REF!+"Data!A1"');
  expect(result.names.UNCHANGED).toBe(names.UNCHANGED);
  expect(names.RANGE.referenceError).toBeUndefined();
  expect(names.CONSTANT.sheetId).toBe("data");
});

it("rejects deletion of the last visible sheet even when hidden sheets remain", () => {
  expect(prepareSheetRemoval({...base, sheets: {...base.sheets, output: {...base.sheets.output, visibility: "hidden"}}})).toMatchObject({status: "rejected", code: "lastVisibleSheet"});
  expect(prepareSheetRemoval({...base, order: ["data"]})).toMatchObject({status: "rejected", code: "lastVisibleSheet"});
  expect(prepareSheetRemoval({...base, sheetId: "missing"})).toMatchObject({status: "rejected", code: "missingSheet"});
});

it("finds table/range Pivot sources transitively and blocks surviving consumers", () => {
  const input = {...base, tables: [{id: "table", sheetId: "data"}], pivotSources: [
    {kind: "table" as const, id: "table-source", tableId: "table"}, {kind: "range" as const, id: "range-source", sheetId: "data"},
  ], pivots: [{id: "pivot", sheetId: "output", sourceId: "table-source"}]};
  expect(prepareSheetRemoval(input)).toMatchObject({status: "rejected", code: "pivotSourceInUse"});
  expect(prepareSheetRemoval({...input, pivots: [{id: "pivot", sheetId: "output", sourceId: "range-source"}]})).toMatchObject({status: "rejected", code: "pivotSourceInUse"});
  expect(prepareSheetRemoval({...input, pivots: [{id: "pivot", sheetId: "data", sourceId: "table-source"}]})).toMatchObject({
    status: "prepared", removedTables: ["table"], removedPivotSources: ["table-source", "range-source"], removedPivots: ["pivot"],
  });
});

import { WorkbookRuntime } from "../WorkbookRuntime";
import { readStoredCell } from "../internal/cell-store";
import type { CalculatedCell, AuthoredCell } from "../model/workbook";
import { FORMULA_FUNCTION_PACK as reference } from "@msheet/formula-pack-reference";

it("deletes through the command boundary with permanent direct references, dynamic reads and exact history", async () => {
  const runtime = new WorkbookRuntime({formulaFunctionPacks: [reference]}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Output"});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "7"}]});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-2", writes: [
    {row: 0, col: 0, input: "=Sheet1!A1"}, {row: 1, col: 0, input: '=INDIRECT("Sheet1!A1")'},
  ]});
  const before = runtime.read().state;
  let notifications = 0; runtime.subscribe(() => notifications++);
  const deleted = await runtime.execute({kind: "sheet.delete", sheetId: "sheet-1"});
  expect(deleted.status).toBe("committed");
  if (deleted.status !== "committed") return;
  const after = runtime.read().state;
  expect(after.document.sheetOrder).toEqual(["sheet-2"]);
  expect(after.document.sheets["sheet-1"]).toBeUndefined();
  expect(after.calculation.cells["sheet-1"]).toBeUndefined();
  expect(readStoredCell<AuthoredCell>(after.document.sheets["sheet-2"].cells, 0, 0)).toMatchObject({value: {content: {formula: "=#REF!"}}});
  for (const row of [0, 1]) expect(readStoredCell<CalculatedCell>(after.calculation.cells["sheet-2"], row, 0)).toMatchObject({value: {value: {kind: "error", type: "#REF!"}}});
  expect(notifications).toBe(1);
  await runtime.restore(deleted.commit.history, "undo"); expect(runtime.read().state).toBe(before);
  await runtime.restore(deleted.commit.history, "redo"); expect(runtime.read().state).toBe(after);
  await runtime.execute({kind: "sheet.create", name: "Sheet1"});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-3", writes: [{row: 0, col: 0, input: "11"}]});
  expect(readStoredCell<CalculatedCell>(runtime.read().state.calculation.cells["sheet-2"], 0, 0)).toMatchObject({value: {value: {kind: "error", type: "#REF!"}}});
  expect(readStoredCell<CalculatedCell>(runtime.read().state.calculation.cells["sheet-2"], 1, 0)).toMatchObject({value: {value: {kind: "number", value: 11}}});
});

it("rejects last-visible or missing sheet deletion and rolls back later batch failures", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  expect(await runtime.execute({kind: "sheet.delete", sheetId: "sheet-1"})).toMatchObject({status: "rejected", code: "lastVisibleSheet"});
  await runtime.execute({kind: "sheet.create", name: "Other"});
  const before = runtime.read().state;
  let notifications = 0; runtime.subscribe(() => notifications++);
  expect(await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "sheet.delete", sheetId: "sheet-1"}, {kind: "sheet.delete", sheetId: "missing"},
  ]})).toMatchObject({status: "rejected", code: "missingSheet"});
  expect(runtime.read().state).toBe(before); expect(notifications).toBe(0);
});
