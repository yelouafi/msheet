import { describe, expect, it } from "vitest";
import {
  createGridSurfaceCellPointResolver,
  createGridSurfaceInteractionResolver,
  createGridSurfaceSheetPointResolver,
} from "../grid-surface-interaction-resolver";
import { gridRenderController } from "../grid-render-controller";
import { buildGridLayoutMetrics } from "../spreadsheet-ui-layout";
import type {
  GridInteractionFrameModel,
  SheetPoint,
} from "../spreadsheet-ui-renderer";
import type { SelectionState } from "../spreadsheet-ui-session";

const chrome = {
  columnHeaderHeight: 24,
  rowHeaderWidth: 50,
};
const selection: SelectionState = {
  activeCell: { row: 0, col: 0 },
  ranges: [{
    start: { row: 0, col: 0 },
    end: { row: 0, col: 0 },
  }],
};

describe("grid surface interaction resolver", () => {
  it("centralizes grid point conversion for lightweight and frame hit tests", () => {
    const layout = buildGridLayoutMetrics({
      cols: 5,
      defaultColumnWidth: 100,
      defaultRowHeight: 24,
      rows: 5,
    });
    const renderTransaction = gridRenderController.buildRenderTransaction({
      chrome,
      layout,
      viewport: {
        height: 160,
        scrollLeft: 0,
        scrollTop: 0,
        width: 320,
      },
    });
    const interactionFrameModel: GridInteractionFrameModel = {
      fillModel: {
        editingCell: null,
        selection,
      },
      layout,
      renderTransaction,
      tableModel: {
        activeCell: selection.activeCell,
        activeSheetId: "sheet-1",
        editingCell: null,
        tables: [],
      },
      tableResizePreview: null,
    };
    const grid = createGridHost({
      left: 10,
      top: 20,
    });
    const getGrid = () => grid;
    const clientX = 10 + chrome.rowHeaderWidth + 100 + 12;
    const clientY = 20 + chrome.columnHeaderHeight + 10;
    const sheetPoint: SheetPoint = { x: 112, y: 10 };

    const getCellFromPoint = createGridSurfaceCellPointResolver({
      getGrid,
      layout,
      renderTransaction,
    });
    const getSheetPointFromPoint = createGridSurfaceSheetPointResolver({
      getGrid,
      renderTransaction,
    });
    const resolver = createGridSurfaceInteractionResolver({
      getGrid,
      getSheetPointFromPoint: () => sheetPoint,
      interactionFrameModel,
    });

    expect(getCellFromPoint(clientX, clientY)).toEqual({ row: 0, col: 1 });
    expect(getSheetPointFromPoint(clientX, clientY)).toEqual(sheetPoint);
    expect(resolver.getCellFromPoint(clientX, clientY)).toEqual({ row: 0, col: 1 });
    expect(resolver.getColumnHeaderFromPoint(clientX)).toBe(1);
    expect(resolver.getSheetPointFromPoint(clientX, clientY)).toBe(sheetPoint);
  });

  it("returns null when the grid host is unavailable", () => {
    const layout = buildGridLayoutMetrics({
      cols: 1,
      defaultColumnWidth: 100,
      defaultRowHeight: 24,
      rows: 1,
    });
    const renderTransaction = gridRenderController.buildRenderTransaction({
      chrome,
      layout,
      viewport: {
        height: 160,
        scrollLeft: 0,
        scrollTop: 0,
        width: 320,
      },
    });
    const getCellFromPoint = createGridSurfaceCellPointResolver({
      getGrid: () => null,
      layout,
      renderTransaction,
    });

    expect(getCellFromPoint(0, 0)).toBeNull();
  });
});

function createGridHost({
  left,
  top,
}: {
  left: number;
  top: number;
}) {
  return {
    getBoundingClientRect: () => ({
      bottom: top + 160,
      height: 160,
      left,
      right: left + 320,
      toJSON: () => ({}),
      top,
      width: 320,
      x: left,
      y: top,
    }),
    scrollLeft: 0,
    scrollTop: 0,
  };
}
