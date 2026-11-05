import {getCellBorderStyle} from "@msheet/core/borders";
import type {CellCommentThread, CellRange} from "@msheet/core/types";
import {DEFAULT_WORKSHEET_PRINT_SETTINGS} from "@msheet/core/print-settings";
import {createPivotRangeSource} from "@msheet/pivot";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "@msheet/workbook-runtime";
import {describe, expect, it} from "vitest";
import {parseXlsxWorkbook} from "../index";
import {serializeRuntimeXlsxWorkbook, parseRuntimeXlsxWorkbook} from "../runtime";
import type {XlsxBridgeDocument} from "../xlsx-bridge-document";

type DeleteShift = "up" | "left";

const DELETE_RANGE: CellRange = {
  start: { row: 3, col: 3 },
  end: { row: 4, col: 4 },
};

const FINAL_RANGE: CellRange = DELETE_RANGE;

const THREAD: CellCommentThread = {
  persons: [{
    id: "61111111-1111-4111-8111-111111111111",
    displayName: "Ada",
  }],
  comments: [{
    id: "62222222-2222-4222-8222-222222222222",
    personId: "61111111-1111-4111-8111-111111111111",
    createdAt: "2026-08-22T16:30:00.000Z",
    text: "Preserve the shifted XLSX bundle",
  }],
};

function sourceRange(shift: DeleteShift): CellRange {
  return shift === "up"
    ? { start: { row: 5, col: 3 }, end: { row: 6, col: 4 } }
    : { start: { row: 3, col: 5 }, end: { row: 4, col: 6 } };
}

function sheetByName(document: XlsxBridgeDocument, name: string) {
  const entry = Object.entries(document.sheets).find(([, sheet]) => sheet.name === name);
  if (!entry) throw new Error(`Expected worksheet ${name}.`);
  return { id: entry[0], sheet: entry[1] };
}

type Runtime = ReturnType<typeof createWorkbookRuntime>;
async function commit(runtime: Runtime, command: WorkbookCommand) {
  expect(await runtime.execute(command)).toMatchObject({status: "committed"});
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
    const pivotSourceId = "delete-" + shift + "-xlsx-source";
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

describe("XLSX Delete Cells Shift Up/Left compatibility", () => {
  it.each(["up", "left"] as const)(
    "round-trips supported post-delete %s semantics with explicit font-loss diagnostics",
    async (shift) => {
      const runtime = await createDeletedRuntime(shift);
      try {
      const before = runtime.snapshot(), deleted = before.document();
      const serialized = await serializeRuntimeXlsxWorkbook(deleted);
      const parsed = await parseXlsxWorkbook(serialized.bytes);
      const grid = sheetByName(parsed.state, "Grid");
      const audit = sheetByName(parsed.state, "Audit");

      expect(serialized.warnings).toEqual([
        {code: "hyperlinks", message: "Colorless hyperlink fonts retain the supported hyperlink presentation; Excel named hyperlink styles are not preserved."},
        {code: "unsupported-cell-style", message: "Inherited workbook text colors on separate ordinary fonts were exported as explicit copies of the same raw color specification; later default-spec changes will not reach them."},
      ]);
      expect(parsed.warnings).toEqual([{code: "hyperlinks", message: "Colorless hyperlink fonts retain the supported hyperlink presentation; Excel named hyperlink styles are not preserved."}]);
      expect(grid.sheet.cells["3,3"]).toMatchObject({
        input: "Region",
        format: { align: "center", bgColor: "#dbeafe", bold: true },
        hyperlink: {
          kind: "external",
          target: "https://example.test/delete-cells",
          tooltip: "Shifted bundle",
        },
        note: { author: "Grace", text: "Shift this note" },
        commentThread: THREAD,
      });
      expect(grid.sheet.cells["4,4"]).toMatchObject({
        input: "=40+2",
        format: { displayFormat: "0.00", italic: true },
      });
      expect(getCellBorderStyle(grid.sheet.borderEdges, 3, 3, "top")).toEqual({
        color: "#2563eb",
        lineStyle: "dashed",
        width: 2,
      });
      expect(grid.sheet.conditionalFormats).toContainEqual(expect.objectContaining({
        ranges: [FINAL_RANGE],
        condition: { type: "text", operator: "contains", value: "East" },
      }));
      expect(grid.sheet.dataValidationRules).toContainEqual(expect.objectContaining({
        ranges: [FINAL_RANGE],
        condition: expect.objectContaining({
          kind: "list",
          source: { kind: "literal", values: ["Region", "Amount", "East", "42"] },
        }),
      }));
      expect(Object.values(parsed.state.namedRanges ?? {})).toContainEqual(
        expect.objectContaining({
          name: "ShiftedOwner",
          sheetId: grid.id,
          start: FINAL_RANGE.start,
          end: FINAL_RANGE.end,
        }),
      );
      expect(grid.sheet.printSettings?.printArea).toEqual([FINAL_RANGE]);
      expect(audit.sheet.cells["0,0"]?.input).toBe("=Grid!D4");
      expect(audit.sheet.cells["1,0"]?.hyperlink).toEqual({
        kind: "range",
        sheetId: grid.id,
        range: FINAL_RANGE,
      });

      const pivotSource = Object.values(parsed.state.pivotSources ?? {})
        .find((source) => source.kind === "range");
      expect(pivotSource).toMatchObject({
        kind: "range",
        sheetId: grid.id,
        range: FINAL_RANGE,
      });
      expect(Object.values(parsed.state.pivotTables ?? {})).toContainEqual(
        expect.objectContaining({ sheetId: audit.id }),
      );
      const chart = Object.values(parsed.state.sheetObjects ?? {})
        .find((object) => object.kind === "chart");
      expect(chart).toMatchObject({
        kind: "chart",
        sheetId: audit.id,
        chart: {
          type: "column",
          source: {
            kind: "range",
            orientation: "columns",
            sheetId: grid.id,
            range: FINAL_RANGE,
          },
        },
      });
      const current = await parseRuntimeXlsxWorkbook(serialized.bytes, {}, {timeZoneOffsetMinutes: 0, time: 1000, randomSeed: 42});
      expect(current.warnings).toEqual([{code: "hyperlinks", message: "Colorless hyperlink fonts retain the supported hyperlink presentation; Excel named hyperlink styles are not preserved."}]);
      const loaded = loadWorkbookRuntime(current.document, {}, error => {throw error;});
      expect(loaded.status).toBe("loaded");
      if (loaded.status !== "loaded") throw Error(loaded.message);
      try {
        const snapshot = loaded.runtime.snapshot();
        expect(snapshot.cell(grid.id, {row: 4, col: 4})?.value).toEqual({kind: "number", value: 42});
        expect(snapshot.cell(audit.id, {row: 0, col: 0})?.value).toBe("Region");
        const chartId = Object.keys(current.document.sheetObjects)[0];
        expect(snapshot.chartData(chartId)?.series[0].points.map(point => point.y.numericValue)).toEqual([42]);
        const pivotId = Object.keys(current.document.pivotTables)[0];
        expect(current.document.results.pivots[pivotId].sourceSnapshot.records).toHaveLength(1);
        expect(Object.values(current.document.results.pivots[pivotId].sourceSnapshot.records[0])).toContainEqual({kind: "number", value: 42});
        expect(snapshot.document()).toEqual(current.document);
      } finally {loaded.runtime.dispose();}
      expect(runtime.snapshot()).toBe(before);
      expect(runtime.snapshot().document()).toEqual(deleted);
      } finally {runtime.dispose();}
    },
  );
});
