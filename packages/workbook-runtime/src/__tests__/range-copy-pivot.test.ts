import {expect, it} from "vitest";
import {WorkbookRuntime} from "../WorkbookRuntime";
import {loadWorkbookRuntime} from "../index";
import {readStoredCell} from "../internal/cell-store";
import type {AuthoredCell} from "../model/workbook";
import type {GeneratedCell} from "../model/generated-sheet";
const sourceId = "sheet-1", reportId = "sheet-2";
async function fixture() {
  const runtime = new WorkbookRuntime({rows: 20, cols: 20}, () => {});
  expect((await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "sheet.create", name: "Report"},
    {kind: "cells.write", sheetId: sourceId, writes: [
      {row: 0, col: 0, input: "Group"}, {row: 0, col: 1, input: "Region"}, {row: 0, col: 2, input: "Amount"},
      {row: 1, col: 0, input: "A"}, {row: 1, col: 1, input: "X"}, {row: 1, col: 2, input: "3"},
      {row: 2, col: 0, input: "B"}, {row: 2, col: 1, input: "Y"}, {row: 2, col: 2, input: "7"},
    ]},
    {kind: "pivot.create", name: "Report", sheetId: reportId, anchor: {row: 0, col: 0},
      source: {kind: "range", sheetId: sourceId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 2}}, fieldIds: ["group", "region", "amount"], refreshPolicy: "manual"},
      definition: {rowFieldIds: ["group"], columnFieldIds: ["region"], filters: [],
        measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum", displayFormat: "0.00"}]}},
  ]})).status).toBe("committed");
  return runtime;
}
it("materializes Pivot results as independent literal cells with formats and reloads them", async () => {
  const runtime = await fixture(), before = runtime.snapshot(), state = runtime.read().state;
  const region = state.calculation.generated[reportId].regions[0], start = {row: 10, col: 10};
  expect((await runtime.execute({kind: "range.copy", sourceSheetId: reportId, sourceRange: region.range, targetSheetId: reportId, targetStart: start})).status).toBe("committed");
  let numeric = 0, blank = 0;
  for (let row = region.range.start.row; row <= region.range.end.row; row++) for (let col = region.range.start.col; col <= region.range.end.col; col++) {
    const original = before.cell(reportId, {row, col}), destination = {row: start.row + row, col: start.col + col};
    const copied = runtime.snapshot().cell(reportId, destination);
    expect(copied?.value ?? null).toEqual(original?.value ?? null);
    const authored = readStoredCell<AuthoredCell>(runtime.read().state.document.sheets[reportId].cells, destination.row, destination.col);
    if (authored.present) expect(authored.value.content.kind).toBe("literal");
    if (original?.value === null) blank++;
    const generated = readStoredCell<GeneratedCell>(state.calculation.generated[reportId].cells, row, col);
    if (generated.present && generated.value.displayFormat) {
      numeric++;
      expect(copied?.format?.displayFormat).toBe(generated.value.displayFormat);
    }
  }
  expect(numeric).toBeGreaterThan(0); expect(blank).toBeGreaterThan(0);
  expect(runtime.read().state.document.pivotTables).toEqual(state.document.pivotTables);
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(runtime.snapshot().document())), {}, () => {});
  if (loaded.status !== "loaded") throw new Error(loaded.message);
  expect(loaded.runtime.snapshot().document()).toEqual(runtime.snapshot().document());
  expect((await loaded.runtime.execute({kind: "cells.write", sheetId: reportId, writes: [{...start, input: "Independent"}]})).status).toBe("committed");
});
it("rejects copying into a blank Pivot result and rolls back an earlier batch write", async () => {
  const runtime = await fixture(), region = runtime.read().state.calculation.generated[reportId].regions[0];
  let blank: {row: number; col: number} | undefined;
  for (let row = region.range.start.row; row <= region.range.end.row; row++) for (let col = region.range.start.col; col <= region.range.end.col; col++)
    if (runtime.snapshot().cell(reportId, {row, col})?.value === null) blank = {row, col};
  expect(blank).toBeDefined();
  const before = runtime.read();
  expect(await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "cells.write", sheetId: sourceId, writes: [{row: 9, col: 0, input: "Temporary"}]},
    {kind: "range.copy", sourceSheetId: sourceId, sourceRange: {start: {row: 1, col: 2}, end: {row: 1, col: 2}}, targetSheetId: reportId, targetStart: blank!},
  ]})).toMatchObject({status: "rejected", code: "invalidRangeCopy"});
  expect(runtime.read()).toBe(before);
});
