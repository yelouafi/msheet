import { describe, expect, it } from "vitest";
import type { SpreadsheetTable } from "../types";
import {
  getSpreadsheetTableVisibleBounds,
  getSpreadsheetTableDataBodyBounds,
  isSpreadsheetTableHeaderRowVisible,
} from "../tables";

it("excludes headers and totals independently, including empty and totals-only bodies", () => {
  const single = {start: {row: 0, col: 0}, end: {row: 0, col: 0}};
  expect(getSpreadsheetTableDataBodyBounds(table({range: single, hasHeaders: false, showTotals: true}))).toBeNull();
  expect(getSpreadsheetTableDataBodyBounds(table({range: single, hasHeaders: true}))).toBeNull();
  expect(getSpreadsheetTableDataBodyBounds(table({range: single, hasHeaders: false}))).toEqual({topLeft: single.start, bottomRight: single.end});
  expect(getSpreadsheetTableDataBodyBounds(table({range: {start: {row: 2, col: 1}, end: {row: 1, col: 0}}, hasHeaders: true, showTotals: true}))).toBeNull();
  expect(getSpreadsheetTableDataBodyBounds(table({hasHeaders: false, showTotals: true}))).toEqual({topLeft: {row: 4, col: 2}, bottomRight: {row: 7, col: 4}});
});

function table(overrides: Partial<SpreadsheetTable> = {}): SpreadsheetTable {
  return {
    id: "table_1",
    name: "Table1",
    sheetId: "sheet-1",
    range: {
      start: { row: 4, col: 2 },
      end: { row: 8, col: 4 },
    },
    hasHeaders: true,
    columns: [
      { id: "column_1", name: "Product", index: 0 },
      { id: "column_2", name: "Qty", index: 1 },
      { id: "column_3", name: "Date", index: 2 },
    ],
    ...overrides,
  };
}

describe("spreadsheet tables", () => {
  it("excludes hidden header rows from visible table bounds", () => {
    const hiddenHeaderTable = table({
      style: {
        showHeaderRow: false,
        showFilterButtons: false,
        bandedRows: true,
        bandedColumns: false,
        firstColumn: false,
        lastColumn: false,
      },
    });

    expect(isSpreadsheetTableHeaderRowVisible(hiddenHeaderTable)).toBe(false);
    expect(getSpreadsheetTableVisibleBounds(hiddenHeaderTable)).toEqual({
      topLeft: { row: 5, col: 2 },
      bottomRight: { row: 8, col: 4 },
    });
  });

  it("keeps tables without header metadata fully visible", () => {
    const headerlessTable = table({
      hasHeaders: false,
      style: {
        showHeaderRow: false,
        showFilterButtons: false,
        bandedRows: true,
        bandedColumns: false,
        firstColumn: false,
        lastColumn: false,
      },
    });

    expect(isSpreadsheetTableHeaderRowVisible(headerlessTable)).toBe(false);
    expect(getSpreadsheetTableVisibleBounds(headerlessTable)).toEqual({
      topLeft: { row: 4, col: 2 },
      bottomRight: { row: 8, col: 4 },
    });
  });
});
