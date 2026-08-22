import { createBorderEdgeKey } from "@msheet/core/borders";
import type { CellCommentThread, CellRange } from "@msheet/core/types";
import {
  createPivotRangeSource,
  SpreadsheetEngine,
  type WorkbookDocument,
} from "@msheet/workbook";
import { describe, expect, it } from "vitest";
import { parseNativeWorkbook, serializeNativeWorkbook } from "../index";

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

function createDeletedDocument(shift: DeleteShift): WorkbookDocument {
  const engine = new SpreadsheetEngine({ cols: 16, persistence: null, rows: 20 });
  const gridSheetId = engine.getState().sheetOrder[0]!;
  expect(engine.renameSheet(gridSheetId, "Grid")).toBe(true);
  const auditSheetId = engine.addSheet();
  expect(engine.renameSheet(auditSheetId, "Audit")).toBe(true);
  const source = sourceRange(shift);

  expect(engine.writeCells([{
    kind: "input",
    sheetId: gridSheetId,
    ...DELETE_RANGE.start,
    input: "delete",
  }, {
    kind: "input",
    sheetId: gridSheetId,
    ...source.start,
    input: "Region",
    format: { align: "center", bgColor: "#dbeafe", bold: true },
    hyperlink: {
      kind: "external",
      target: "https://example.test/delete-cells",
      tooltip: "Shifted bundle",
    },
    note: { author: "Grace", text: "Shift this note" },
    commentThread: THREAD,
  }, {
    kind: "input",
    sheetId: gridSheetId,
    row: source.start.row,
    col: source.end.col,
    input: "Amount",
  }, {
    kind: "input",
    sheetId: gridSheetId,
    row: source.end.row,
    col: source.start.col,
    input: "East",
  }, {
    kind: "input",
    sheetId: gridSheetId,
    ...source.end,
    input: "=40+2",
    formulaMode: "canonical",
    format: { displayFormat: "0.00", italic: true },
  }])).toEqual({ ok: true });
  expect(engine.patchBorderEdges(gridSheetId, [{
    key: createBorderEdgeKey("horizontal", source.start.row, source.start.col),
    owner: "end",
    style: { color: "#2563eb", lineStyle: "dashed", width: 2 },
  }])).toEqual({ ok: true });

  expect(engine.addConditionalFormatRule(gridSheetId, {
    ranges: [source],
    condition: { type: "text", operator: "contains", value: "East" },
    format: { bold: true, textColor: "#1d4ed8" },
  })).not.toBeNull();
  expect(engine.addListDataValidationRule(gridSheetId, {
    ranges: [source],
    values: ["Region", "Amount", "East", "42"],
    invalidBehavior: "allow",
  })).not.toBeNull();
  expect(engine.defineNamedRange("ShiftedOwner", {
    sheetId: gridSheetId,
    start: source.start,
    end: source.end,
  })).toBe(true);
  expect(engine.setWorksheetPrintSettings(gridSheetId, { printArea: [source] })).toBe(true);

  expect(engine.setCellInput(auditSheetId, 0, 0, `=Grid!${shift === "up" ? "D6" : "F4"}`))
    .toEqual({ ok: true });
  expect(engine.setCellInput(auditSheetId, 1, 0, "Jump")).toEqual({ ok: true });
  expect(engine.setCellHyperlink(auditSheetId, 1, 0, {
    kind: "range",
    sheetId: gridSheetId,
    range: source,
  })).toBe(true);

  const pivotSourceId = `delete-${shift}-native-source`;
  expect(engine.addPivotSource(createPivotRangeSource({
    id: pivotSourceId,
    sheetId: gridSheetId,
    range: source,
  }))).not.toBeNull();
  const pivot = engine.createPivotTable({
    anchor: { row: 6, col: 0 },
    definition: {
      columnFieldIds: [],
      filters: [],
      measures: [{
        caption: "Sum of Amount",
        id: `${pivotSourceId}:sum`,
        sourceFieldId: `${pivotSourceId}:field:2`,
        summarizeBy: "sum",
      }],
      repeatItemLabels: false,
      rowFieldIds: [`${pivotSourceId}:field:1`],
    },
    sheetId: auditSheetId,
    sourceId: pivotSourceId,
  });
  if (!pivot.ok) throw new Error("Expected the native PivotTable fixture.");
  expect(engine.createChartSheetObject(auditSheetId, {
    name: `Delete ${shift} owner`,
    anchor: { cell: { row: 1, col: 6 }, width: 360, height: 220 },
    chart: {
      type: "column",
      source: {
        kind: "range",
        orientation: "columns",
        sheetId: gridSheetId,
        range: source,
      },
    },
  })).not.toBeNull();

  expect(engine.deleteRangeCells({
    sheetId: gridSheetId,
    range: DELETE_RANGE,
    shift,
  })).toEqual({ ok: true, changed: true });
  expect(engine.getCellData(gridSheetId, FINAL_RANGE.start.row, FINAL_RANGE.start.col))
    .toMatchObject({ input: "Region", note: { author: "Grace", text: "Shift this note" } });
  expect(engine.getCellData(auditSheetId, 0, 0)?.input).toBe("=Grid!D4");

  return engine.createWorkbookDocument();
}

describe("native Delete Cells Shift Up/Left compatibility", () => {
  it.each(["up", "left"] as const)(
    "preserves the complete post-delete %s document exactly",
    (shift) => {
      const source = createDeletedDocument(shift);
      const parsed = parseNativeWorkbook(serializeNativeWorkbook(source));

      expect(parsed.migratedFromVersion).toBeNull();
      expect(parsed.state).toEqual(source);
    },
  );

  it.each(["up", "left"] as const)(
    "round-trips detached table charts and dropped one-cell merges after shift %s",
    (shift) => {
      const engine = new SpreadsheetEngine({ cols: 12, persistence: null, rows: 12 });
      const sheetId = engine.getState().sheetOrder[0]!;
      const chartSheetId = engine.addSheet();
      [["Category", "Value"], ["A", "10"]].forEach((row, rowIndex) => {
        row.forEach((input, colIndex) => {
          expect(engine.setCellInput(sheetId, rowIndex + 1, colIndex + 1, input))
            .toEqual({ ok: true });
        });
      });
      const table = engine.createTableFromRange(sheetId, {
        topLeft: { row: 1, col: 1 },
        bottomRight: { row: 2, col: 2 },
      });
      expect(table).not.toBeNull();
      const chart = engine.createChartSheetObject(chartSheetId, {
        anchor: { cell: { row: 0, col: 0 } },
        chart: {
          source: {
            kind: "table",
            tableId: table!.id,
            columnIds: table!.columns.map((column) => column.id),
            orientation: "columns",
          },
        },
      });
      expect(chart).not.toBeNull();
      expect(engine.deleteRangeCells({
        sheetId,
        range: { start: { row: 1, col: 1 }, end: { row: 2, col: 2 } },
        shift,
      })).toEqual({ ok: true, changed: true });

      const merge = shift === "up"
        ? { topLeft: { row: 5, col: 5 }, bottomRight: { row: 6, col: 5 } }
        : { topLeft: { row: 5, col: 5 }, bottomRight: { row: 5, col: 6 } };
      expect(engine.mergeRange(sheetId, merge)).toEqual({ ok: true, changed: true });
      expect(engine.deleteRangeCells({
        sheetId,
        range: { start: { row: 5, col: 5 }, end: { row: 5, col: 5 } },
        shift,
      })).toEqual({ ok: true, changed: true });

      const source = engine.createWorkbookDocument();
      const parsed = parseNativeWorkbook(serializeNativeWorkbook(source));
      expect(engine.getTable(table!.id)).toBeUndefined();
      expect(engine.getSheetObject(chart!.id)?.chart?.source).toBeUndefined();
      expect(engine.getSheet(sheetId)?.merges).toEqual({});
      expect(parsed.state).toEqual(source);
    },
  );
});
