import { describe, expect, it } from "vitest";
import { DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT } from "@msheet/core/spreadsheet-defaults";
import { buildGridLayoutMetrics } from "@msheet/grid-layout";
import {
  getGridCellAtPoint,
  getGridOverlayViewportRect,
  getSheetPointFromGridPoint,
  hitTestGridOverlay,
} from "../grid-hit-testing";
import { buildGridRenderTransaction } from "../transaction";

const chrome = {
  columnHeaderHeight: 24,
  rowHeaderWidth: 50,
};

function createLayout() {
  return buildGridLayoutMetrics({
    cols: 20,
    defaultColumnWidth: DEFAULT_COL_WIDTH,
    defaultRowHeight: DEFAULT_ROW_HEIGHT,
    rows: 100,
  });
}

describe("grid hit testing", () => {
  it("maps grid-local points into sheet coordinates with a live viewport", () => {
    const renderTransaction = buildGridRenderTransaction({
      chrome,
      layout: createLayout(),
      viewport: {
        height: 240,
        scrollLeft: DEFAULT_COL_WIDTH,
        scrollTop: DEFAULT_ROW_HEIGHT,
        width: 420,
      },
    });

    expect(getSheetPointFromGridPoint({
      point: { x: chrome.rowHeaderWidth + 12, y: chrome.columnHeaderHeight + 10 },
      renderTransaction,
      viewport: {
        scrollLeft: DEFAULT_COL_WIDTH * 2,
        scrollTop: DEFAULT_ROW_HEIGHT * 3,
      },
    })).toEqual({
      x: DEFAULT_COL_WIDTH * 2 + 12,
      y: DEFAULT_ROW_HEIGHT * 3 + 10,
    });
  });

  it("resolves cells across frozen and scrolled panes", () => {
    const layout = createLayout();
    const renderTransaction = buildGridRenderTransaction({
      chrome,
      freeze: { frozenColumns: 1, frozenRows: 1 },
      layout,
      viewport: {
        height: 240,
        scrollLeft: DEFAULT_COL_WIDTH * 2,
        scrollTop: DEFAULT_ROW_HEIGHT * 3,
        width: 420,
      },
    });

    expect(getGridCellAtPoint({
      layout,
      point: { x: chrome.rowHeaderWidth + 10, y: chrome.columnHeaderHeight + 10 },
      renderTransaction,
    })).toEqual({ col: 0, row: 0 });

    expect(getGridCellAtPoint({
      layout,
      point: {
        x: chrome.rowHeaderWidth + DEFAULT_COL_WIDTH + 10,
        y: chrome.columnHeaderHeight + DEFAULT_ROW_HEIGHT + 10,
      },
      renderTransaction,
      viewport: {
        scrollLeft: DEFAULT_COL_WIDTH * 4,
        scrollTop: DEFAULT_ROW_HEIGHT * 5,
      },
    })).toEqual({ col: 5, row: 6 });
  });

  it("starts cell hit testing at the viewport origin when headings are hidden", () => {
    const layout = createLayout();
    const renderTransaction = buildGridRenderTransaction({
      chrome: { columnHeaderHeight: 0, rowHeaderWidth: 0 },
      freeze: { frozenColumns: 1, frozenRows: 1 },
      layout,
      viewport: {
        height: 240,
        scrollLeft: DEFAULT_COL_WIDTH * 2,
        scrollTop: DEFAULT_ROW_HEIGHT * 3,
        width: 420,
      },
    });

    expect(renderTransaction.sheetSurfaceRect).toMatchObject({ left: 0, top: 0 });
    expect(getGridCellAtPoint({
      layout,
      point: { x: 10, y: 10 },
      renderTransaction,
    })).toEqual({ col: 0, row: 0 });
    expect(getGridCellAtPoint({
      layout,
      point: {
        x: DEFAULT_COL_WIDTH + 10,
        y: DEFAULT_ROW_HEIGHT + 10,
      },
      renderTransaction,
      viewport: {
        scrollLeft: DEFAULT_COL_WIDTH * 4,
        scrollTop: DEFAULT_ROW_HEIGHT * 5,
      },
    })).toEqual({ col: 5, row: 6 });
  });

  it("projects overlay placements back into the viewport for hit testing", () => {
    const renderTransaction = buildGridRenderTransaction({
      chrome,
      freeze: { frozenColumns: 1, frozenRows: 1 },
      layout: createLayout(),
      viewport: {
        height: 240,
        scrollLeft: DEFAULT_COL_WIDTH * 3,
        scrollTop: DEFAULT_ROW_HEIGHT * 2,
        width: 420,
      },
    });
    const target = {
      rect: {
        left: DEFAULT_COL_WIDTH * 3,
        top: DEFAULT_ROW_HEIGHT * 2,
        width: 8,
        height: 8,
      },
      stickyLeftOffset: DEFAULT_COL_WIDTH * 3,
      stickyTopOffset: DEFAULT_ROW_HEIGHT * 2,
      stickyX: true,
      stickyY: true,
    };

    expect(getGridOverlayViewportRect(renderTransaction, target)).toEqual({
      left: chrome.rowHeaderWidth,
      top: chrome.columnHeaderHeight,
      width: 8,
      height: 8,
    });
    expect(hitTestGridOverlay({
      point: { x: chrome.rowHeaderWidth + 4, y: chrome.columnHeaderHeight + 4 },
      renderTransaction,
      target,
    })).toBe(true);
    expect(hitTestGridOverlay({
      point: { x: chrome.rowHeaderWidth + 12, y: chrome.columnHeaderHeight + 4 },
      renderTransaction,
      target,
    })).toBe(false);
  });
});
