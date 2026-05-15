import { describe, expect, it } from "vitest";
import type { SpreadsheetTable } from "@msheet/core/types";
import { buildGridLayoutMetrics } from "@msheet/grid-layout";
import {
  createGridSheetOverlayViewModel,
} from "../index";
import { buildGridRenderTransaction } from "../transaction";

const chrome = {
  columnHeaderHeight: 24,
  rowHeaderWidth: 50,
};

describe("grid sheet overlay view model", () => {
  it("composes filter header buttons and table total picker into one sheet overlay model", () => {
    const layout = buildGridLayoutMetrics({
      cols: 6,
      defaultColumnWidth: 100,
      defaultRowHeight: 30,
      rows: 8,
    });
    const renderTransaction = buildGridRenderTransaction({
      chrome,
      layout,
      viewport: {
        height: 500,
        scrollLeft: 100,
        scrollTop: 0,
        width: 420,
      },
    });
    const table = createTable();
    const model = createGridSheetOverlayViewModel({
      activeFilterHeaderMenuSource: {
        col: 3,
        target: {
          kind: "range",
          sheetId: "sheet-1",
        },
      },
      filterHeaders: [{
        bounds: {
          topLeft: { row: 0, col: 1 },
          bottomRight: { row: 5, col: 3 },
        },
        columns: [{
          col: 3,
          filtered: true,
          headerLabel: "Amount",
          sorted: false,
        }],
        target: {
          kind: "range",
          sheetId: "sheet-1",
        },
      }],
      layout,
      renderTransaction,
      tableModel: {
        activeCell: { row: 3, col: 2 },
        activeSheetId: "sheet-1",
        editingCell: null,
        tables: [table],
      },
    });

    expect(model.filterHeaderButtons).toEqual([{
      col: 3,
      filtered: true,
      headerLabel: "Amount",
      id: "filter-header-button:range:sheet-1:3",
      kind: "filter-header-button",
      rect: {
        height: 18,
        left: 278,
        top: 6,
        width: 18,
      },
      sorted: false,
      target: {
        kind: "range",
        sheetId: "sheet-1",
      },
      targetKey: "range:sheet-1",
    }]);
    expect(model.activeFilterHeaderButton).toBe(model.filterHeaderButtons[0]);
    expect(model.activeFilterHeaderMenuAnchor).toEqual({
      button: model.filterHeaderButtons[0],
      id: "filter-header-menu-anchor:range:sheet-1:3",
      kind: "filter-header-menu-anchor",
      position: {
        left: 278,
        top: 28,
      },
      rect: {
        height: 18,
        left: 278,
        top: 6,
        width: 18,
      },
    });
    expect(model.tableTotalRowPicker).toMatchObject({
      activeCell: { row: 3, col: 2 },
      buttonRect: {
        height: 24,
        left: 199,
        top: 93,
        width: 22,
      },
      columnIndex: 1,
      id: "table-total-row-picker:table-1:1",
      kind: "table-total-row-picker",
      menuRect: {
        height: 256,
        left: 41,
        top: 122,
        width: 180,
      },
      table,
      tableId: "table-1",
      totalFunction: "sum",
    });
  });
});

function createTable(): SpreadsheetTable {
  return {
    columns: [
      { id: "column-1", index: 0, name: "Name" },
      { id: "column-2", index: 1, name: "Amount", total: { function: "sum" } },
      { id: "column-3", index: 2, name: "Date" },
    ],
    hasHeaders: true,
    id: "table-1",
    name: "Table1",
    range: {
      start: { row: 1, col: 1 },
      end: { row: 3, col: 3 },
    },
    sheetId: "sheet-1",
    showTotals: true,
  };
}
