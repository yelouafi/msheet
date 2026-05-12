import type { SpreadsheetTable } from "@msheet/core/types";
import { buildGridLayoutMetrics } from "@msheet/grid-layout";
import { describe, expect, it, vi } from "vitest";
import {
  createGridTableResizeDragController,
  type GridTableResizeDragActions,
  type GridTableResizeDragKeyboardEvent,
  type GridTableResizeDragMouseEvent,
} from "../grid-table-resize-drag-controller";
import type { GridSheetPointResolver } from "../grid-surface-interaction-resolver";

function makeTable(): SpreadsheetTable {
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
      end: { row: 2, col: 2 },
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
    },
  };
}

function createActions(
  overrides: Partial<GridTableResizeDragActions> = {},
): GridTableResizeDragActions {
  return {
    beginTableResizeDrag: vi.fn(),
    commitTableResize: vi.fn(),
    endTableResizeDrag: vi.fn(),
    focusGrid: vi.fn(),
    setTableResizePreview: vi.fn(),
    ...overrides,
  };
}

const layout = buildGridLayoutMetrics({
  cols: 6,
  defaultColumnWidth: 100,
  defaultRowHeight: 24,
  rows: 6,
});

describe("grid table resize drag controller", () => {
  it("starts, previews, and commits table resize drags", () => {
    const actions = createActions();
    const getSheetPointFromPoint = vi.fn<GridSheetPointResolver>((clientX, clientY) => ({
      x: clientX,
      y: clientY,
    }));
    const controller = createGridTableResizeDragController<
      GridTableResizeDragMouseEvent,
      GridTableResizeDragKeyboardEvent
    >({
      getActions: () => actions,
      getLayout: () => layout,
      getSheetPointFromPoint: () => getSheetPointFromPoint,
    });

    expect(controller.startTableResizeDrag(makeTable())).toBe(true);
    controller.onWindowMouseMove({ clientX: 455, clientY: 130 });
    controller.onWindowMouseUp({ clientX: 370, clientY: 108 });
    controller.onWindowMouseMove({ clientX: 455, clientY: 130 });

    expect(actions.focusGrid).toHaveBeenCalledTimes(1);
    expect(actions.beginTableResizeDrag).toHaveBeenCalledTimes(1);
    expect(actions.setTableResizePreview).toHaveBeenCalledTimes(3);
    expect(actions.setTableResizePreview).toHaveBeenNthCalledWith(1, {
      tableId: "table-1",
      bounds: {
        topLeft: { row: 0, col: 0 },
        bottomRight: { row: 2, col: 2 },
      },
    });
    expect(actions.setTableResizePreview).toHaveBeenNthCalledWith(2, {
      tableId: "table-1",
      bounds: {
        topLeft: { row: 0, col: 0 },
        bottomRight: { row: 4, col: 4 },
      },
    });
    expect(actions.setTableResizePreview).toHaveBeenNthCalledWith(3, null);
    expect(actions.commitTableResize).toHaveBeenCalledWith("table-1", {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 4, col: 3 },
    });
    expect(actions.endTableResizeDrag).toHaveBeenCalledTimes(1);
  });

  it("cancels active drags from Escape without committing", () => {
    const actions = createActions();
    const controller = createGridTableResizeDragController<
      GridTableResizeDragMouseEvent,
      GridTableResizeDragKeyboardEvent
    >({
      getActions: () => actions,
      getLayout: () => layout,
      getSheetPointFromPoint: () => () => ({ x: 455, y: 130 }),
    });

    controller.startTableResizeDrag(makeTable());
    controller.onWindowMouseMove({ clientX: 455, clientY: 130 });
    controller.onWindowKeyDown({ key: "Enter" });
    controller.onWindowKeyDown({ key: "Escape" });
    controller.onWindowMouseUp({ clientX: 370, clientY: 108 });

    expect(actions.commitTableResize).not.toHaveBeenCalled();
    expect(actions.setTableResizePreview).toHaveBeenLastCalledWith(null);
    expect(actions.endTableResizeDrag).toHaveBeenCalledTimes(1);
  });
});
