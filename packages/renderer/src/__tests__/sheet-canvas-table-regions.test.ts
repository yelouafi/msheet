import { describe, expect, it } from "vitest";
import type { SpreadsheetTable } from "@msheet/core/types";
import { getCanvasTableRegions } from "../sheet-canvas-table-regions";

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

describe("sheet canvas table regions", () => {
  it("marks a table active when the active cell is inside its visible bounds", () => {
    expect(getCanvasTableRegions([makeTable()], { row: 2, col: 2 })).toEqual([{
      active: true,
      bounds: {
        topLeft: { row: 1, col: 1 },
        bottomRight: { row: 4, col: 3 },
      },
      id: "table-1",
      name: "Table1",
      showTotals: false,
    }]);
  });

  it("uses visible bounds for hidden-header tables", () => {
    expect(getCanvasTableRegions([
      makeTable({
        showTotals: true,
        style: {
          bandedColumns: false,
          bandedRows: true,
          firstColumn: false,
          lastColumn: false,
          showFilterButtons: true,
          showHeaderRow: false,
        },
      }),
    ], { row: 1, col: 1 })).toEqual([{
      active: false,
      bounds: {
        topLeft: { row: 2, col: 1 },
        bottomRight: { row: 4, col: 3 },
      },
      id: "table-1",
      name: "Table1",
      showTotals: true,
    }]);
  });
});
