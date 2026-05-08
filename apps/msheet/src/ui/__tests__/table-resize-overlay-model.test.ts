import { describe, expect, it } from "vitest";
import type { SpreadsheetTable } from "../spreadsheet-ui-session";
import {
  getTableResizeFrameBounds,
  getTableResizeLayoutRect,
} from "../table-resize-overlay-model";
import { buildGridLayoutMetrics } from "../spreadsheet-ui-layout";

function makeTable(style: Partial<NonNullable<SpreadsheetTable["style"]>> = {}): SpreadsheetTable {
  return {
    id: "table-1",
    name: "Table1",
    sheetId: "sheet-1",
    range: {
      start: { row: 0, col: 0 },
      end: { row: 2, col: 2 },
    },
    hasHeaders: true,
    columns: [
      { id: "col-1", index: 0, name: "Product" },
      { id: "col-2", index: 1, name: "Qty" },
      { id: "col-3", index: 2, name: "Price" },
    ],
    style: {
      showHeaderRow: true,
      showFilterButtons: true,
      bandedRows: true,
      bandedColumns: false,
      firstColumn: false,
      lastColumn: false,
      ...style,
    },
  };
}

describe("table resize overlay model", () => {
  it("frames hidden-header table resize previews from the visible row", () => {
    const layout = buildGridLayoutMetrics({
      rows: 6,
      cols: 6,
      defaultColumnWidth: 100,
      defaultRowHeight: 24,
      columnWidths: {},
      rowHeights: {},
      hiddenColumns: {},
      hiddenRows: {},
    });
    const bounds = {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 4, col: 3 },
    };

    const hiddenHeaderFrameBounds = getTableResizeFrameBounds(
      makeTable({ showHeaderRow: false }),
      bounds,
    );
    expect(hiddenHeaderFrameBounds).toEqual({
      topLeft: { row: 1, col: 0 },
      bottomRight: { row: 4, col: 3 },
    });
    expect(getTableResizeLayoutRect(layout, hiddenHeaderFrameBounds)).toMatchObject({
      top: 24,
      height: 96,
    });

    const visibleHeaderFrameBounds = getTableResizeFrameBounds(
      makeTable({ showHeaderRow: true }),
      bounds,
    );
    expect(visibleHeaderFrameBounds).toEqual(bounds);
    expect(getTableResizeLayoutRect(layout, visibleHeaderFrameBounds)).toMatchObject({
      top: 0,
      height: 120,
    });
  });
});
