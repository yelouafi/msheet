import { describe, expect, it } from "vitest";
import type { SpreadsheetTable } from "@msheet/core/types";
import { buildGridLayoutMetrics } from "@msheet/grid-layout";
import { getTableSelectionHit } from "../table-selection-hit-testing";

function createLayout() {
  return buildGridLayoutMetrics({
    cols: 8,
    defaultColumnWidth: 100,
    defaultRowHeight: 24,
    rows: 12,
  });
}

function createTable(style: Partial<NonNullable<SpreadsheetTable["style"]>> = {}): SpreadsheetTable {
  return {
    columns: [
      { id: "col-1", index: 0, name: "Product" },
      { id: "col-2", index: 1, name: "Qty" },
      { id: "col-3", index: 2, name: "Price" },
    ],
    hasHeaders: true,
    id: "table-1",
    name: "Table1",
    range: {
      end: { row: 3, col: 2 },
      start: { row: 0, col: 0 },
    },
    sheetId: "sheet-1",
    style: {
      bandedColumns: false,
      bandedRows: true,
      firstColumn: false,
      lastColumn: false,
      showFilterButtons: true,
      showHeaderRow: true,
      ...style,
    },
  };
}

describe("table selection hit testing", () => {
  it("hits table columns, rows, and the table corner edge", () => {
    const layout = createLayout();
    const table = createTable();

    expect(getTableSelectionHit({
      activeSheetId: "sheet-1",
      layout,
      point: { x: 150, y: 3 },
      tables: [table],
    })).toEqual({
      bounds: {
        bottomRight: { row: 3, col: 1 },
        topLeft: { row: 1, col: 1 },
      },
      includeHeaders: false,
      kind: "column",
      tableId: "table-1",
    });

    expect(getTableSelectionHit({
      activeSheetId: "sheet-1",
      clickCount: 2,
      layout,
      point: { x: 150, y: 3 },
      tables: [table],
    })).toEqual({
      bounds: {
        bottomRight: { row: 3, col: 1 },
        topLeft: { row: 0, col: 1 },
      },
      includeHeaders: true,
      kind: "column",
      tableId: "table-1",
    });

    expect(getTableSelectionHit({
      activeSheetId: "sheet-1",
      layout,
      point: { x: 3, y: 30 },
      tables: [table],
    })).toEqual({
      bounds: {
        bottomRight: { row: 1, col: 2 },
        topLeft: { row: 1, col: 0 },
      },
      includeHeaders: true,
      kind: "row",
      tableId: "table-1",
    });

    expect(getTableSelectionHit({
      activeSheetId: "sheet-1",
      layout,
      point: { x: 3, y: 3 },
      tables: [table],
    })).toEqual({
      bounds: {
        bottomRight: { row: 3, col: 2 },
        topLeft: { row: 1, col: 0 },
      },
      includeHeaders: false,
      kind: "table",
      tableId: "table-1",
    });
  });

  it("uses the visible edge when a table header row is hidden", () => {
    const layout = createLayout();
    const table = createTable({ showHeaderRow: false });

    expect(getTableSelectionHit({
      activeSheetId: "sheet-1",
      clickCount: 2,
      layout,
      point: { x: 150, y: 27 },
      tables: [table],
    })).toEqual({
      bounds: {
        bottomRight: { row: 3, col: 1 },
        topLeft: { row: 1, col: 1 },
      },
      includeHeaders: true,
      kind: "column",
      tableId: "table-1",
    });
  });
});
