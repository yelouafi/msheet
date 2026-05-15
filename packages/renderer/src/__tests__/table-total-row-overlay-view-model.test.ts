import { describe, expect, it } from "vitest";
import { buildGridLayoutMetrics } from "@msheet/grid-layout";
import {
  createGridTableTotalRowOverlayViewModel,
  type GridTableTotalRowOverlayTableSource,
} from "../table-total-row-overlay-view-model";
import { buildGridRenderTransaction } from "../transaction";

type TotalFunction = "none" | "sum";

const chrome = {
  columnHeaderHeight: 24,
  rowHeaderWidth: 50,
};

describe("table total row overlay view model", () => {
  it("projects the total row picker into the overlay host", () => {
    const layout = createLayout();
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

    const model = createGridTableTotalRowOverlayViewModel({
      activeCell: { row: 3, col: 2 },
      activeSheetId: "sheet-1",
      defaultTotalFunction: "none" as TotalFunction,
      layout,
      renderTransaction,
      tables: [table],
    });

    expect(model).toMatchObject({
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
    expect(model?.commands.createSetTotalCommand("none")).toEqual({
      kind: "setTableColumnTotal",
      tableId: "table-1",
      columnIndex: 1,
      totalFunction: "none",
    });
    expect(model?.commands.dispatchCommand({
      kind: "setTableColumnTotal",
      tableId: "table-1",
      columnIndex: 1,
      totalFunction: "sum",
    })).toBe(false);
  });

  it("uses the provided semantic command model", () => {
    const layout = createLayout();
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
    let commandInput: { tableId: string; columnIndex: number } | null = null;
    let dispatchedTotalFunction: TotalFunction | null = null;

    const model = createGridTableTotalRowOverlayViewModel({
      activeCell: { row: 3, col: 2 },
      activeSheetId: "sheet-1",
      createCommandModel: (tableId, columnIndex) => {
        commandInput = { tableId, columnIndex };
        return {
          createSetTotalCommand: (totalFunction) => ({
            kind: "setTableColumnTotal",
            tableId,
            columnIndex,
            totalFunction,
          }),
          dispatchCommand: (command) => {
            dispatchedTotalFunction = command.totalFunction as TotalFunction;
            return true;
          },
        };
      },
      defaultTotalFunction: "none" as TotalFunction,
      layout,
      renderTransaction,
      tables: [createTable()],
    });

    expect(model?.commands.createSetTotalCommand("sum")).toEqual({
      kind: "setTableColumnTotal",
      tableId: "table-1",
      columnIndex: 1,
      totalFunction: "sum",
    });
    expect(model?.commands.dispatchCommand(
      model.commands.createSetTotalCommand("sum"),
    )).toBe(true);
    expect(dispatchedTotalFunction).toBe("sum");
    expect(commandInput).toEqual({ tableId: "table-1", columnIndex: 1 });
  });

  it("returns null outside the active table total row", () => {
    const layout = createLayout();
    const renderTransaction = buildGridRenderTransaction({
      chrome,
      layout,
      viewport: {
        height: 500,
        scrollLeft: 0,
        scrollTop: 0,
        width: 420,
      },
    });

    expect(createGridTableTotalRowOverlayViewModel({
      activeCell: { row: 2, col: 2 },
      activeSheetId: "sheet-1",
      defaultTotalFunction: "none" as TotalFunction,
      layout,
      renderTransaction,
      tables: [createTable()],
    })).toBeNull();
  });

  it("returns null while editing", () => {
    const layout = createLayout();
    const renderTransaction = buildGridRenderTransaction({
      chrome,
      layout,
      viewport: {
        height: 500,
        scrollLeft: 0,
        scrollTop: 0,
        width: 420,
      },
    });

    expect(createGridTableTotalRowOverlayViewModel({
      activeCell: { row: 3, col: 2 },
      activeSheetId: "sheet-1",
      defaultTotalFunction: "none" as TotalFunction,
      editingCell: { row: 3, col: 2 },
      layout,
      renderTransaction,
      tables: [createTable()],
    })).toBeNull();
  });
});

function createLayout() {
  return buildGridLayoutMetrics({
    cols: 6,
    defaultColumnWidth: 100,
    defaultRowHeight: 30,
    rows: 8,
  });
}

function createTable(): GridTableTotalRowOverlayTableSource<TotalFunction> {
  return {
    columns: [
      {},
      { total: { function: "sum" } },
      {},
    ],
    id: "table-1",
    range: {
      start: { row: 1, col: 1 },
      end: { row: 3, col: 3 },
    },
    sheetId: "sheet-1",
    showTotals: true,
  };
}
