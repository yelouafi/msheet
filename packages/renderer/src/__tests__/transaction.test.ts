import { describe, expect, it } from "vitest";
import { buildGridLayoutMetrics } from "@msheet/grid-layout";
import { DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT } from "@msheet/core/spreadsheet-defaults";
import {
  buildGridRenderTransaction,
  getSheetOverlayRenderGeometry,
  getSheetPointFromSurfacePoint,
  type CellRenderPane,
} from "../transaction";

const chrome = {
  rowHeaderWidth: 50,
  columnHeaderHeight: 24,
};

function createLayout() {
  return buildGridLayoutMetrics({
    cols: 20,
    rows: 100,
    defaultColumnWidth: DEFAULT_COL_WIDTH,
    defaultRowHeight: DEFAULT_ROW_HEIGHT,
  });
}

function paneById(panes: CellRenderPane[], id: CellRenderPane["id"]): CellRenderPane {
  const pane = panes.find((candidate) => candidate.id === id);
  if (!pane) throw new Error(`Missing pane ${id}`);
  return pane;
}

describe("grid render transactions", () => {
  it("builds body and frozen panes from one scroll snapshot", () => {
    const surfaceWidth = 400 - chrome.rowHeaderWidth;
    const surfaceHeight = 200 - chrome.columnHeaderHeight;
    const frozenWidth = DEFAULT_COL_WIDTH;
    const frozenHeight = 2 * DEFAULT_ROW_HEIGHT;
    const bodyWidth = surfaceWidth - frozenWidth;
    const bodyHeight = surfaceHeight - frozenHeight;
    const bodySheetLeft = 5 * DEFAULT_COL_WIDTH;
    const bodySheetTop = 7 * DEFAULT_ROW_HEIGHT;
    const bodyColEnd = Math.floor((bodySheetLeft + bodyWidth - 0.001) / DEFAULT_COL_WIDTH);
    const bodyRowEnd = Math.floor((bodySheetTop + bodyHeight - 0.001) / DEFAULT_ROW_HEIGHT);
    const transaction = buildGridRenderTransaction({
      chrome,
      freeze: { frozenColumns: 1, frozenRows: 2 },
      layout: createLayout(),
      viewport: {
        scrollLeft: 4 * DEFAULT_COL_WIDTH,
        scrollTop: 5 * DEFAULT_ROW_HEIGHT,
        width: 400,
        height: 200,
      },
    });

    expect(transaction.freeze).toEqual({
      frozenColumns: 1,
      frozenRows: 2,
      height: frozenHeight,
      width: frozenWidth,
    });
    expect(transaction.sheetSurfaceRect).toEqual({
      left: chrome.rowHeaderWidth,
      top: chrome.columnHeaderHeight,
      width: surfaceWidth,
      height: surfaceHeight,
    });

    const body = paneById(transaction.cellPanes, "body");
    const frozenRows = paneById(transaction.cellPanes, "frozen-rows");
    const frozenColumns = paneById(transaction.cellPanes, "frozen-columns");
    const corner = paneById(transaction.cellPanes, "corner");

    expect(body.viewportRect).toEqual({
      left: chrome.rowHeaderWidth + frozenWidth,
      top: chrome.columnHeaderHeight + frozenHeight,
      width: bodyWidth,
      height: bodyHeight,
    });
    expect(body.sheetViewport).toEqual({
      left: bodySheetLeft,
      top: bodySheetTop,
      width: bodyWidth,
      height: bodyHeight,
    });
    expect(body.window).toEqual({
      colStart: 5,
      colEnd: bodyColEnd,
      rowStart: 7,
      rowEnd: bodyRowEnd,
    });

    expect(frozenRows.viewportRect).toEqual({
      left: body.viewportRect.left,
      top: chrome.columnHeaderHeight,
      width: body.viewportRect.width,
      height: frozenHeight,
    });
    expect(frozenRows.sheetViewport.left).toBe(body.sheetViewport.left);
    expect(frozenRows.window).toEqual({
      colStart: body.window.colStart,
      colEnd: body.window.colEnd,
      rowStart: 0,
      rowEnd: 1,
    });

    expect(frozenColumns.viewportRect).toEqual({
      left: chrome.rowHeaderWidth,
      top: body.viewportRect.top,
      width: frozenWidth,
      height: body.viewportRect.height,
    });
    expect(frozenColumns.sheetViewport.top).toBe(body.sheetViewport.top);
    expect(frozenColumns.window).toEqual({
      colStart: 0,
      colEnd: 0,
      rowStart: body.window.rowStart,
      rowEnd: body.window.rowEnd,
    });

    expect(corner.viewportRect).toEqual({
      left: chrome.rowHeaderWidth,
      top: chrome.columnHeaderHeight,
      width: frozenWidth,
      height: frozenHeight,
    });
    expect(corner.sheetViewport).toEqual({
      left: 0,
      top: 0,
      width: frozenWidth,
      height: frozenHeight,
    });
    expect(corner.window).toEqual({
      colStart: 0,
      colEnd: 0,
      rowStart: 0,
      rowEnd: 1,
    });
  });

  it("omits frozen panes when freeze is disabled", () => {
    const transaction = buildGridRenderTransaction({
      chrome,
      layout: createLayout(),
      viewport: {
        scrollLeft: 0,
        scrollTop: 0,
        width: 400,
        height: 200,
      },
    });

    expect(transaction.freeze).toEqual({
      frozenColumns: 0,
      frozenRows: 0,
      height: 0,
      width: 0,
    });
    expect(transaction.cellPanes.map((pane) => pane.id)).toEqual(["body"]);
    expect(transaction.columnHeaderPanes).toHaveLength(1);
    expect(transaction.columnHeaderPanes[0]).toMatchObject({
      axis: "column",
      frozen: false,
      sheetOffset: 0,
    });
    expect(transaction.rowHeaderPanes).toHaveLength(1);
    expect(transaction.rowHeaderPanes[0]).toMatchObject({
      axis: "row",
      frozen: false,
      sheetOffset: 0,
    });
  });

  it("uses the full viewport for the sheet surface when headings are hidden", () => {
    const transaction = buildGridRenderTransaction({
      chrome: { columnHeaderHeight: 0, rowHeaderWidth: 0 },
      freeze: { frozenColumns: 1, frozenRows: 2 },
      layout: createLayout(),
      viewport: {
        scrollLeft: 4 * DEFAULT_COL_WIDTH,
        scrollTop: 5 * DEFAULT_ROW_HEIGHT,
        width: 400,
        height: 200,
      },
    });

    expect(transaction.cornerHeaderRect).toEqual({
      left: 0,
      top: 0,
      width: 0,
      height: 0,
    });
    expect(transaction.sheetSurfaceRect).toEqual({
      left: 0,
      top: 0,
      width: 400,
      height: 200,
    });
    expect(transaction.cellPanes.map((pane) => pane.viewportRect)).toContainEqual({
      left: 0,
      top: 0,
      width: DEFAULT_COL_WIDTH,
      height: 2 * DEFAULT_ROW_HEIGHT,
    });
  });

  it("resolves overlay geometry through the owning frozen pane", () => {
    const transaction = buildGridRenderTransaction({
      chrome,
      freeze: { frozenColumns: 1, frozenRows: 2 },
      layout: createLayout(),
      viewport: {
        scrollLeft: 4 * DEFAULT_COL_WIDTH,
        scrollTop: 5 * DEFAULT_ROW_HEIGHT,
        width: 400,
        height: 200,
      },
    });
    const rect = {
      left: 0,
      top: 7 * DEFAULT_ROW_HEIGHT,
      width: DEFAULT_COL_WIDTH,
      height: DEFAULT_ROW_HEIGHT,
    };

    expect(getSheetOverlayRenderGeometry(transaction, rect)).toMatchObject({
      clipBounds: {
        left: transaction.viewport.scrollLeft,
        top: transaction.viewport.scrollTop + transaction.freeze.height,
        width: transaction.freeze.width,
        height: paneById(transaction.cellPanes, "frozen-columns").sheetViewport.height,
      },
      paneId: "frozen-columns",
      rect: {
        ...rect,
        left: transaction.viewport.scrollLeft,
      },
      stickyLeftOffset: transaction.viewport.scrollLeft,
      stickyX: true,
      stickyY: false,
      visibleRect: {
        ...rect,
        left: transaction.viewport.scrollLeft,
      },
    });
  });

  it("clips body overlay geometry to the scrolled body pane", () => {
    const transaction = buildGridRenderTransaction({
      chrome,
      freeze: { frozenColumns: 1, frozenRows: 2 },
      layout: createLayout(),
      viewport: {
        scrollLeft: 4 * DEFAULT_COL_WIDTH,
        scrollTop: 5 * DEFAULT_ROW_HEIGHT,
        width: 400,
        height: 200,
      },
    });
    const rect = {
      left: DEFAULT_COL_WIDTH,
      top: 2 * DEFAULT_ROW_HEIGHT,
      width: DEFAULT_COL_WIDTH,
      height: DEFAULT_ROW_HEIGHT,
    };

    expect(getSheetOverlayRenderGeometry(transaction, rect)).toMatchObject({
      clipBounds: paneById(transaction.cellPanes, "body").sheetViewport,
      paneId: "body",
      rect,
      stickyX: false,
      stickyY: false,
      visibleRect: null,
    });
  });

  it("uses an anchor rect to keep joined overlay geometry in the source pane", () => {
    const transaction = buildGridRenderTransaction({
      chrome,
      freeze: { frozenColumns: 1, frozenRows: 0 },
      layout: createLayout(),
      viewport: {
        scrollLeft: 4 * DEFAULT_COL_WIDTH,
        scrollTop: 0,
        width: 400,
        height: 200,
      },
    });
    const anchorRect = {
      left: 0,
      top: 3 * DEFAULT_ROW_HEIGHT,
      width: DEFAULT_COL_WIDTH,
      height: 2,
    };
    const joinedRect = {
      ...anchorRect,
      left: -2,
      width: DEFAULT_COL_WIDTH + 4,
    };

    expect(getSheetOverlayRenderGeometry(transaction, joinedRect, { anchorRect })).toMatchObject({
      paneId: "frozen-columns",
      rect: {
        ...joinedRect,
        left: transaction.viewport.scrollLeft + joinedRect.left,
      },
      stickyX: true,
    });
  });

  it("maps surface points through the transaction freeze panes", () => {
    const transaction = buildGridRenderTransaction({
      chrome,
      freeze: { frozenColumns: 1, frozenRows: 2 },
      layout: createLayout(),
      viewport: {
        scrollLeft: 4 * DEFAULT_COL_WIDTH,
        scrollTop: 5 * DEFAULT_ROW_HEIGHT,
        width: 400,
        height: 200,
      },
    });

    expect(getSheetPointFromSurfacePoint(transaction, 12, 10)).toEqual({
      x: 12,
      y: 10,
    });
    expect(getSheetPointFromSurfacePoint(
      transaction,
      DEFAULT_COL_WIDTH + 12,
      (2 * DEFAULT_ROW_HEIGHT) + 10,
    )).toEqual({
      x: (5 * DEFAULT_COL_WIDTH) + 12,
      y: (7 * DEFAULT_ROW_HEIGHT) + 10,
    });
  });

  it("keeps drag points outside the viewport compatible with clamped hit tests", () => {
    const transaction = buildGridRenderTransaction({
      chrome,
      freeze: { frozenColumns: 1, frozenRows: 1 },
      layout: createLayout(),
      viewport: {
        scrollLeft: 3 * DEFAULT_COL_WIDTH,
        scrollTop: 4 * DEFAULT_ROW_HEIGHT,
        width: 400,
        height: 200,
      },
    });

    expect(getSheetPointFromSurfacePoint(transaction, -20, -10)).toEqual({
      x: -20,
      y: -10,
    });
    expect(getSheetPointFromSurfacePoint(transaction, 10_000, 20_000)).toEqual({
      x: 10_000 + transaction.viewport.scrollLeft,
      y: 20_000 + transaction.viewport.scrollTop,
    });
  });

  it("can resolve points against a fresh event scroll snapshot", () => {
    const transaction = buildGridRenderTransaction({
      chrome,
      freeze: { frozenColumns: 1, frozenRows: 2 },
      layout: createLayout(),
      viewport: {
        scrollLeft: 0,
        scrollTop: 0,
        width: 400,
        height: 200,
      },
    });

    expect(getSheetPointFromSurfacePoint(
      transaction,
      DEFAULT_COL_WIDTH + 12,
      (2 * DEFAULT_ROW_HEIGHT) + 10,
      {
        viewport: {
          scrollLeft: 4 * DEFAULT_COL_WIDTH,
          scrollTop: 5 * DEFAULT_ROW_HEIGHT,
        },
      },
    )).toEqual({
      x: (5 * DEFAULT_COL_WIDTH) + 12,
      y: (7 * DEFAULT_ROW_HEIGHT) + 10,
    });
  });
});
