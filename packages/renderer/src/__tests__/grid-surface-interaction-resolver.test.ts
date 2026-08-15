import { describe, expect, it } from "vitest";
import type { SelectionState } from "@msheet/core/types";
import { buildGridLayoutMetrics } from "@msheet/grid-layout";
import { createGridRenderController } from "../grid-render-controller";
import {
  createGridSurfaceCellPointResolver,
  createGridSurfaceInteractionResolver,
  createGridSurfacePointResolverModel,
  createGridSurfaceResolverModel,
  createGridSurfaceSheetPointResolver,
} from "../grid-surface-interaction-resolver";
import type { GridInteractionFrameModel } from "../grid-interaction-hit-testing";
import type { SheetPoint } from "../transaction";

const gridRenderController = createGridRenderController();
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
    const pointResolverModel = createGridSurfacePointResolverModel({
      getGrid,
      layout,
      renderTransaction,
    });
    const resolverModel = createGridSurfaceResolverModel({
      getGrid,
      interactionFrameModel,
    });

    expect(getCellFromPoint(clientX, clientY)).toEqual({ row: 0, col: 1 });
    expect(getSheetPointFromPoint(clientX, clientY)).toEqual(sheetPoint);
    expect(resolver.getCellFromPoint(clientX, clientY)).toEqual({ row: 0, col: 1 });
    expect(resolver.getColumnHeaderFromPoint(clientX)).toBe(1);
    expect(resolver.getSheetPointFromPoint(clientX, clientY)).toBe(sheetPoint);
    expect(pointResolverModel.getCellFromPoint(clientX, clientY)).toEqual({
      row: 0,
      col: 1,
    });
    expect(pointResolverModel.getSheetPointFromPoint(clientX, clientY)).toEqual(
      sheetPoint,
    );
    expect(resolverModel.getCellFromPoint(clientX, clientY)).toEqual({
      row: 0,
      col: 1,
    });
    expect(
      resolverModel.interactionResolver.getColumnHeaderFromPoint(clientX),
    ).toBe(1);
    expect(
      resolverModel.interactionResolver.getSheetPointFromPoint(clientX, clientY),
    ).toEqual(sheetPoint);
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
      left,
      top,
    }),
    scrollLeft: 0,
    scrollTop: 0,
  };
}
