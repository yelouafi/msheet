import type {CellCommentThread, CellRange} from "@msheet/core/types";
import {DEFAULT_WORKSHEET_PRINT_SETTINGS} from "@msheet/core/print-settings";
import {createPivotRangeSource} from "@msheet/pivot";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "@msheet/workbook-runtime";
import {describe, expect, it, vi} from "vitest";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});

type DeleteShift = "up" | "left";

const DELETE_RANGE: CellRange = {
  start: { row: 3, col: 3 },
  end: { row: 4, col: 4 },
};

const FINAL_RANGE: CellRange = DELETE_RANGE;

const THREAD: CellCommentThread = {
  persons: [{
    id: "51111111-1111-4111-8111-111111111111",
    displayName: "Ada",
  }],
  comments: [{
    id: "52222222-2222-4222-8222-222222222222",
    personId: "51111111-1111-4111-8111-111111111111",
    createdAt: "2026-08-22T16:00:00.000Z",
    text: "Preserve the shifted bundle",
  }],
};

function sourceRange(shift: DeleteShift): CellRange {
  return shift === "up"
    ? { start: { row: 5, col: 3 }, end: { row: 6, col: 4 } }
    : { start: { row: 3, col: 5 }, end: { row: 4, col: 6 } };
}

type Runtime = ReturnType<typeof createWorkbookRuntime>;
async function commit(runtime: Runtime, command: WorkbookCommand) {
  expect(await runtime.execute(command)).toMatchObject({status: "committed"});
}
async function roundTrip(runtime: Runtime) {
  const source = runtime.snapshot().document(), adapter = new RuntimeMsheetFormatAdapter({});
  const exported = await adapter.export(source), imported = await adapter.import(exported.bytes);
  expect(exported.diagnostics).toEqual([]); expect(imported.diagnostics).toEqual([]);
  expect(imported.document).toEqual(source);
  const loaded = loadWorkbookRuntime(imported.document, {}, error => {throw error;});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(loaded.message);
  try {
    expect(loaded.runtime.snapshot().document()).toEqual(source);
    for (const object of Object.values(source.sheetObjects)) if (object.kind === "chart") {
      expect(loaded.runtime.snapshot().chartData(object.id)).toEqual(runtime.snapshot().chartData(object.id));
    }
  } finally {loaded.runtime.dispose();}
  expect(runtime.snapshot().document()).toEqual(source);
}

async function createDeletedRuntime(shift: DeleteShift) {
  let runtime = createWorkbookRuntime({cols: 16, rows: 20}, error => {throw error;});
  const gridSheetId = "sheet-1", auditSheetId = "sheet-2", source = sourceRange(shift);
  try {
    await commit(runtime, {kind: "sheet.rename", sheetId: gridSheetId, name: "Grid"});
    await commit(runtime, {kind: "sheet.create", name: "Audit"});
    await commit(runtime, {kind: "cells.write", sheetId: gridSheetId, writes: [
      {...DELETE_RANGE.start, input: "delete"}, {...source.start, input: "Region"},
      {row: source.start.row, col: source.end.col, input: "Amount"},
      {row: source.end.row, col: source.start.col, input: "East"}, {...source.end, input: "=40+2"},
    ]});
    await commit(runtime, {kind: "cells.format", sheetId: gridSheetId, writes: [
      {...source.start, format: {align: "center", bgColor: "#dbeafe", bold: true}},
      {...source.end, format: {displayFormat: "0.00", italic: true}},
    ]});
    await commit(runtime, {kind: "cells.annotate", sheetId: gridSheetId, writes: [{...source.start,
      hyperlink: {kind: "external", target: "https://example.test/delete-cells", tooltip: "Shifted bundle"},
      note: {author: "Grace", text: "Shift this note"}, commentThread: THREAD,
    }]});
    await commit(runtime, {kind: "cells.borders", sheetId: gridSheetId, writes: [{...source.start, side: "top",
      style: {color: "#2563eb", lineStyle: "dashed", width: 2}}]});
    await commit(runtime, {kind: "conditionalFormat.create", sheetId: gridSheetId, definition: {ranges: [source],
      condition: {type: "text", operator: "contains", value: "East"}, format: {bold: true, textColor: "#1d4ed8"}}});
    await commit(runtime, {kind: "dataValidation.create", sheetId: gridSheetId, definition: {ranges: [source], allowBlank: true,
      invalidBehavior: "allow", condition: {kind: "list", source: {kind: "literal", values: ["Region", "Amount", "East", "42"]}}}});
    await commit(runtime, {kind: "name.setRange", name: "ShiftedOwner", sheetId: gridSheetId, ...source});
    await commit(runtime, {kind: "sheet.setPrintSettings", sheetId: gridSheetId, settings: {...DEFAULT_WORKSHEET_PRINT_SETTINGS, printArea: [source]}});
    await commit(runtime, {kind: "cells.write", sheetId: auditSheetId, writes: [
      {row: 0, col: 0, input: shift === "up" ? "=Grid!D6" : "=Grid!F4"}, {row: 1, col: 0, input: "Jump"},
    ]});
    await commit(runtime, {kind: "cells.annotate", sheetId: auditSheetId, writes: [{row: 1, col: 0,
      hyperlink: {kind: "range", sheetId: gridSheetId, range: source}}]});
    const pivotSourceId = "delete-" + shift + "-native-source";
    const document = JSON.parse(JSON.stringify(runtime.snapshot().document()));
    document.pivotSources[pivotSourceId] = createPivotRangeSource({id: pivotSourceId, sheetId: gridSheetId, range: source});
    const loaded = loadWorkbookRuntime(document, {}, error => {throw error;});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(loaded.message);
    runtime.dispose(); runtime = loaded.runtime;
    await commit(runtime, {kind: "pivot.create", name: "PivotTable1", sheetId: auditSheetId, anchor: {row: 6, col: 0},
      source: {kind: "existing", sourceId: pivotSourceId}, definition: {columnFieldIds: [], filters: [], repeatItemLabels: false,
        rowFieldIds: [pivotSourceId + ":field:1"],
        measures: [{caption: "Sum of Amount", id: pivotSourceId + ":sum", sourceFieldId: pivotSourceId + ":field:2", summarizeBy: "sum"}]}});
    await commit(runtime, {kind: "chart.create", definition: {name: "Delete " + shift + " owner", sheetId: auditSheetId, zIndex: 0,
      anchor: {cell: {row: 1, col: 6}, offsetX: 0, offsetY: 0, width: 360, height: 220},
      chart: {type: "column", source: {kind: "range", orientation: "columns", sheetId: gridSheetId, range: source}}}});
    await commit(runtime, {kind: "range.shiftCells", sheetId: gridSheetId, range: DELETE_RANGE,
      axis: shift === "up" ? "row" : "column", operation: "delete"});
    expect(runtime.snapshot().cell(gridSheetId, FINAL_RANGE.start))
      .toMatchObject({input: "Region", note: {author: "Grace", text: "Shift this note"}, commentThread: THREAD});
    expect(runtime.snapshot().cell(auditSheetId, {row: 0, col: 0})?.input).toBe("=Grid!D4");
    return runtime;
  } catch (error) {runtime.dispose(); throw error;}
}

describe("native Delete Cells Shift Up/Left compatibility", () => {
  it.each(["up", "left"] as const)("preserves the complete post-delete %s document exactly", async shift => {
    const runtime = await createDeletedRuntime(shift);
    try {await roundTrip(runtime);} finally {runtime.dispose();}
  });

  it.each(["up", "left"] as const)("round-trips detached table charts and dropped one-cell merges after shift %s", async shift => {
    const runtime = createWorkbookRuntime({cols: 12, rows: 12}, error => {throw error;});
    const sheetId = "sheet-1", chartSheetId = "sheet-2", axis = shift === "up" ? "row" : "column";
    try {
      await commit(runtime, {kind: "sheet.create", name: "Sheet2"});
      await commit(runtime, {kind: "cells.write", sheetId, writes: [["Category", "Value"], ["A", "10"]]
        .flatMap((row, r) => row.map((input, col) => ({row: r + 1, col: col + 1, input})))});
      await commit(runtime, {kind: "table.create", name: "Table1", sheetId, start: {row: 1, col: 1}, end: {row: 2, col: 2}});
      const table = runtime.snapshot().document().tables["table-1"];
      expect(table).toBeDefined();
      await commit(runtime, {kind: "chart.create", definition: {sheetId: chartSheetId, name: "Chart 1", zIndex: 0,
        anchor: {cell: {row: 0, col: 0}, offsetX: 0, offsetY: 0, width: 420, height: 260},
        chart: {source: {kind: "table", tableId: table.id, columnIds: table.columns.map(column => column.id), orientation: "columns"}}}});
      await commit(runtime, {kind: "range.shiftCells", sheetId, range: {start: {row: 1, col: 1}, end: {row: 2, col: 2}}, axis, operation: "delete"});
      await commit(runtime, {kind: "cells.merge", sheetId, range: {start: {row: 5, col: 5},
        end: shift === "up" ? {row: 6, col: 5} : {row: 5, col: 6}}, mode: "all", coveredContent: "reject"});
      await commit(runtime, {kind: "range.shiftCells", sheetId, range: {start: {row: 5, col: 5}, end: {row: 5, col: 5}}, axis, operation: "delete"});
      const source = runtime.snapshot().document();
      expect(source.tables[table.id]).toBeUndefined();
      expect(source.sheetObjects["object-1"]?.chart?.source).toBeUndefined();
      expect(source.sheets[sheetId].merges).toEqual({});
      await roundTrip(runtime);
    } finally {runtime.dispose();}
  });
});
