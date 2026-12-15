import {readSheetFilteredRows} from "../read-sheet-filtered-rows";
import { expect, it } from "vitest";
import { FORMULA_FUNCTION_PACK as aggregates } from "@msheet/formula-pack-aggregates";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { readStoredCell } from "../internal/cell-store";
import type { CalculatedCell } from "../model/workbook";
import type { WorkbookCommand } from "../commands";

const sheetId = "sheet-1", tableId = "table-1";
const hide = {kind: "table.setStyle" as const, tableId, options: {showHeaderRow: false}};
const filter = {kind: "filter.set" as const, target: {kind: "table" as const, sheetId, tableId}, criteria: {0: {type: "greaterThan" as const, value: 5}}};
const subtotal = (runtime: WorkbookRuntime) => readStoredCell<CalculatedCell>(runtime.read().state.calculation.cells[sheetId], 1, 4);
async function fixture() {
  const runtime = new WorkbookRuntime({formulaFunctionPacks: [aggregates]}, () => {});
  expect(await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "9"}, {row: 2, col: 0, input: "3"},
      {row: 0, col: 4, input: "Visible"}, {row: 1, col: 4, input: "=SUBTOTAL(109,Sales[Amount])"}]},
    {kind: "table.create", sheetId, name: "Sales", start: {row: 0, col: 0}, end: {row: 2, col: 0}}, filter,
  ]})).toMatchObject({status: "committed"});
  expect(subtotal(runtime)).toMatchObject({value: {value: {value: 9}}});
  return runtime;
}

it("settles header hiding, filter removal and manual row visibility in one exact reversible commit", async () => {
  const runtime = await fixture();
  expect(await runtime.execute({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 1, hidden: true}]})).toMatchObject({status: "committed"});
  expect(subtotal(runtime)).toMatchObject({value: {value: {value: 0}}});
  const before = runtime.read().state, observed: unknown[] = [];
  runtime.subscribe(() => observed.push(subtotal(runtime)));
  const result = await runtime.execute(hide);
  expect(result.status).toBe("committed"); if (result.status !== "committed") return;
  const after = runtime.read().state;
  expect(observed).toMatchObject([{value: {value: {value: 12}}}]);
  expect(after.document.tables[tableId]).toMatchObject({hasHeaders: true, style: {showHeaderRow: false, showFilterButtons: false}});
  expect(after.document.tables[tableId].range).toBe(before.document.tables[tableId].range);
  expect(after.document.tables[tableId].columns).toBe(before.document.tables[tableId].columns);
  expect(after.document.tables[tableId].filter).toBeUndefined();
  expect(after.document.sheets[sheetId].cells).toBe(before.document.sheets[sheetId].cells);
  expect(readSheetFilteredRows(after.document, sheetId)).toEqual({});
  await runtime.restore(result.commit.history, "undo"); expect(runtime.read().state).toBe(before);
  await runtime.restore(result.commit.history, "redo"); expect(runtime.read().state).toBe(after);
  expect(await runtime.execute(hide)).toMatchObject({status: "unchanged"});
  expect(await runtime.execute(filter)).toMatchObject({status: "rejected"});
  expect(runtime.read().state).toBe(after);
  expect(await runtime.execute({kind: "table.setStyle", tableId, options: {showHeaderRow: true, showFilterButtons: true}})).toMatchObject({status: "committed"});
  expect(runtime.read().state.document.tables[tableId].filter).toBeUndefined();
  expect(subtotal(runtime)).toMatchObject({value: {value: {value: 12}}});
});

it("owns submitted options, preserves filters for visual changes, and rejects malformed patches atomically", async () => {
  const runtime = await fixture();
  const previousFilter = runtime.read().state.document.tables[tableId].filter;
  const options = {bandedRows: false, firstColumn: true};
  const pending = runtime.execute({kind: "table.setStyle", tableId, options});
  options.bandedRows = true;
  expect(await pending).toMatchObject({status: "committed"});
  expect(runtime.read().state.document.tables[tableId]).toMatchObject({style: {bandedRows: false, firstColumn: true}});
  expect(runtime.read().state.document.tables[tableId].filter).toBe(previousFilter);
  const before = runtime.read().state;
  for (const options of [null, [], {unknown: true}, {bandedRows: "false"}, {showHeaderRow: undefined}]) {
    expect(await runtime.execute({kind: "table.setStyle", tableId, options} as unknown as WorkbookCommand)).toMatchObject({status: "rejected"});
    expect(runtime.read().state).toBe(before);
  }
  expect(await runtime.execute({kind: "workbook.batch", commands: [hide, {kind: "table.setStyle", tableId: "missing", options: {lastColumn: true}}]})).toMatchObject({status: "rejected"});
  expect(runtime.read().state).toBe(before);
  expect(await runtime.execute({kind: "table.setStyle", tableId, options: {}})).toMatchObject({status: "unchanged"});
});

it("refreshes an automatic Pivot fed by visibility-sensitive formulas before publication", async () => {
  const runtime = await fixture();
  await runtime.execute({kind: "sheet.create", name: "Report"});
  expect(await runtime.execute({kind: "pivot.create", name: "Report", sheetId: "sheet-2", anchor: {row: 0, col: 0},
    source: {kind: "range", sheetId, range: {start: {row: 0, col: 4}, end: {row: 1, col: 4}}, fieldIds: ["visible"], refreshPolicy: "onSourceChange"},
    definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "visible", caption: "Sum", summarizeBy: "sum"}]}})).toMatchObject({status: "committed"});
  const before = runtime.read().state.calculation.pivots["pivot-1"];
  let publications = 0; runtime.subscribe(() => publications++);
  expect(await runtime.execute(hide)).toMatchObject({status: "committed"});
  const after = runtime.read().state.calculation.pivots["pivot-1"];
  expect(publications).toBe(1);
  expect(after.sourceSnapshot.records[0].visible).toEqual({kind: "number", value: 12});
  expect(after.sourceRevision).toBe(before.sourceRevision + 1);
  expect(before.sourceSnapshot.records[0].visible).toEqual({kind: "number", value: 9});
});
