import { describe, expect, it } from "vitest";
import type { SpreadsheetTable } from "@msheet/core/types";
import {
  TABLE_BANDED_COLUMN_FILL,
  TABLE_BANDED_ROW_FILL,
  TABLE_EMPHASIZED_COLUMN_FILL,
  TABLE_HEADER_FILL,
  TABLE_HEADER_TEXT,
  TABLE_TOTAL_ROW_FILL,
} from "../sheet-canvas-types";
import { getCanvasTableCellStyle } from "../sheet-canvas-table-style";

function makeTable(overrides: Partial<SpreadsheetTable> = {}): SpreadsheetTable {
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
      end: { row: 4, col: 3 },
      start: { row: 1, col: 1 },
    },
    sheetId: "sheet-1",
    style: {
      bandedColumns: false,
      bandedRows: true,
      firstColumn: false,
      lastColumn: false,
      showFilterButtons: true,
      showHeaderRow: true,
    },
    ...overrides,
  };
}

describe("sheet canvas table cell style", () => {
  it("styles visible table header cells", () => {
    expect(getCanvasTableCellStyle([makeTable()], { row: 1, col: 2 })).toEqual({
      backgroundColor: TABLE_HEADER_FILL,
      bold: true,
      textColor: TABLE_HEADER_TEXT,
    });
  });

  it("hides header cells when the table header row is disabled", () => {
    expect(getCanvasTableCellStyle([
      makeTable({
        style: {
          bandedColumns: false,
          bandedRows: true,
          firstColumn: false,
          lastColumn: false,
          showFilterButtons: true,
          showHeaderRow: false,
        },
      }),
    ], { row: 1, col: 2 })).toEqual({
      backgroundColor: null,
      hidden: true,
    });
  });

  it("styles total row and emphasized columns", () => {
    expect(getCanvasTableCellStyle([
      makeTable({
        showTotals: true,
        style: {
          bandedColumns: false,
          bandedRows: true,
          firstColumn: false,
          lastColumn: true,
          showFilterButtons: true,
          showHeaderRow: true,
        },
      }),
    ], { row: 4, col: 3 })).toEqual({
      backgroundColor: TABLE_TOTAL_ROW_FILL,
      bold: true,
    });

    expect(getCanvasTableCellStyle([
      makeTable({
        style: {
          bandedColumns: false,
          bandedRows: true,
          firstColumn: true,
          lastColumn: false,
          showFilterButtons: true,
          showHeaderRow: true,
        },
      }),
    ], { row: 2, col: 1 })).toEqual({
      backgroundColor: TABLE_EMPHASIZED_COLUMN_FILL,
      bold: true,
    });
  });

  it("applies banded row and column fills", () => {
    expect(getCanvasTableCellStyle([makeTable()], { row: 2, col: 2 })).toEqual({
      backgroundColor: TABLE_BANDED_ROW_FILL,
      bold: false,
    });

    expect(getCanvasTableCellStyle([
      makeTable({
        style: {
          bandedColumns: true,
          bandedRows: false,
          firstColumn: false,
          lastColumn: false,
          showFilterButtons: true,
          showHeaderRow: true,
        },
      }),
    ], { row: 3, col: 1 })).toEqual({
      backgroundColor: TABLE_BANDED_COLUMN_FILL,
      bold: false,
    });
  });

  it("ignores cells outside tables", () => {
    expect(getCanvasTableCellStyle([makeTable()], { row: 0, col: 0 })).toBeNull();
  });
});
