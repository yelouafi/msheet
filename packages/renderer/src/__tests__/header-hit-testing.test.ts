import { describe, expect, it } from "vitest";
import { DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT } from "@msheet/core/spreadsheet-defaults";
import { buildGridLayoutMetrics } from "@msheet/grid-layout";
import {
  getGridHeaderColumnAtPoint,
  getGridHeaderRowAtPoint,
  hitTestGridHeader,
} from "../header-hit-testing";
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

function createTransaction({
  freeze = null,
  scrollLeft = 0,
  scrollTop = 0,
}: {
  freeze?: { frozenColumns: number; frozenRows: number } | null;
  scrollLeft?: number;
  scrollTop?: number;
} = {}) {
  return buildGridRenderTransaction({
    chrome,
    freeze,
    layout: createLayout(),
    viewport: {
      height: 240,
      scrollLeft,
      scrollTop,
      width: 420,
    },
  });
}

describe("grid header hit testing", () => {
  it("hits corner, column headers, row headers, and resize gutters", () => {
    const layout = createLayout();
    const renderTransaction = createTransaction();

    expect(hitTestGridHeader({
      layout,
      point: { x: chrome.rowHeaderWidth / 2, y: chrome.columnHeaderHeight / 2 },
      renderTransaction,
    })).toEqual({ kind: "corner" });

    expect(hitTestGridHeader({
      layout,
      point: { x: chrome.rowHeaderWidth + DEFAULT_COL_WIDTH + 12, y: 12 },
      renderTransaction,
    })).toEqual({
      col: 1,
      kind: "column",
      resizeCol: null,
      resizeWidth: 0,
    });

    expect(hitTestGridHeader({
      layout,
      point: { x: chrome.rowHeaderWidth + DEFAULT_COL_WIDTH - 2, y: 12 },
      renderTransaction,
    })).toEqual({
      col: 0,
      kind: "column",
      resizeCol: 0,
      resizeWidth: DEFAULT_COL_WIDTH,
    });

    expect(hitTestGridHeader({
      layout,
      point: { x: 12, y: chrome.columnHeaderHeight + (2 * DEFAULT_ROW_HEIGHT) + 10 },
      renderTransaction,
    })).toEqual({
      kind: "row",
      resizeHeight: 0,
      resizeRow: null,
      row: 2,
    });

    expect(hitTestGridHeader({
      layout,
      point: { x: 12, y: chrome.columnHeaderHeight + DEFAULT_ROW_HEIGHT - 2 },
      renderTransaction,
    })).toEqual({
      kind: "row",
      resizeHeight: DEFAULT_ROW_HEIGHT,
      resizeRow: 0,
      row: 0,
    });
  });

  it("uses live viewport offsets for scrolled and frozen header regions", () => {
    const layout = createLayout();
    const renderTransaction = createTransaction({
      freeze: { frozenColumns: 1, frozenRows: 1 },
      scrollLeft: DEFAULT_COL_WIDTH,
      scrollTop: DEFAULT_ROW_HEIGHT,
    });

    expect(hitTestGridHeader({
      layout,
      point: { x: chrome.rowHeaderWidth + 20, y: 12 },
      renderTransaction,
      viewport: {
        scrollLeft: DEFAULT_COL_WIDTH * 3,
        scrollTop: DEFAULT_ROW_HEIGHT * 4,
      },
    })).toEqual({
      col: 0,
      kind: "column",
      resizeCol: null,
      resizeWidth: 0,
    });

    expect(hitTestGridHeader({
      layout,
      point: { x: chrome.rowHeaderWidth + DEFAULT_COL_WIDTH + 20, y: 12 },
      renderTransaction,
      viewport: {
        scrollLeft: DEFAULT_COL_WIDTH * 3,
        scrollTop: DEFAULT_ROW_HEIGHT * 4,
      },
    })).toEqual({
      col: 4,
      kind: "column",
      resizeCol: null,
      resizeWidth: 0,
    });

    expect(hitTestGridHeader({
      layout,
      point: { x: 12, y: chrome.columnHeaderHeight + DEFAULT_ROW_HEIGHT + 10 },
      renderTransaction,
      viewport: {
        scrollLeft: DEFAULT_COL_WIDTH * 3,
        scrollTop: DEFAULT_ROW_HEIGHT * 4,
      },
    })).toEqual({
      kind: "row",
      resizeHeight: 0,
      resizeRow: null,
      row: 5,
    });
  });

  it("uses the matched split header lane offset for hits, drags, and resize gutters", () => {
    const layout = createLayout();
    const renderTransaction = buildGridRenderTransaction({
      chrome,
      layout,
      splitPane: {
        activePaneId: "left",
        preference: { verticalRatio: 0.5 },
        scrolls: {
          left: { scrollLeft: 0, scrollTop: 0 },
          right: { scrollLeft: DEFAULT_COL_WIDTH * 5, scrollTop: 0 },
        },
      },
      viewport: {
        height: 240,
        scrollLeft: 0,
        scrollTop: 0,
        width: 420,
      },
    });
    const rightHeader = renderTransaction.columnHeaderPanes[1]!;
    const point = {
      x: rightHeader.viewportRect.left + 20,
      y: 12,
    };

    expect(hitTestGridHeader({
      layout,
      point,
      renderTransaction,
      viewport: { scrollLeft: 0, scrollTop: 0 },
    })).toEqual({
      col: 5,
      kind: "column",
      resizeCol: null,
      resizeWidth: 0,
    });
    expect(getGridHeaderColumnAtPoint({
      layout,
      point,
      renderTransaction,
      viewport: { scrollLeft: 0, scrollTop: 0 },
    })).toBe(5);

    expect(hitTestGridHeader({
      layout,
      point: {
        x: rightHeader.viewportRect.left + DEFAULT_COL_WIDTH - 2,
        y: 12,
      },
      renderTransaction,
    })).toMatchObject({
      col: 5,
      resizeCol: 5,
      resizeWidth: DEFAULT_COL_WIDTH,
    });
  });

  it("uses the matched split row-header lane offset", () => {
    const layout = createLayout();
    const renderTransaction = buildGridRenderTransaction({
      chrome,
      layout,
      splitPane: {
        activePaneId: "top",
        preference: { horizontalRatio: 0.5 },
        scrolls: {
          top: { scrollLeft: 0, scrollTop: 0 },
          bottom: { scrollLeft: 0, scrollTop: DEFAULT_ROW_HEIGHT * 8 },
        },
      },
      viewport: {
        height: 240,
        scrollLeft: 0,
        scrollTop: 0,
        width: 420,
      },
    });
    const bottomHeader = renderTransaction.rowHeaderPanes[1]!;
    const point = {
      x: 12,
      y: bottomHeader.viewportRect.top + 8,
    };

    expect(hitTestGridHeader({ layout, point, renderTransaction })).toEqual({
      kind: "row",
      resizeHeight: 0,
      resizeRow: null,
      row: 8,
    });
    expect(getGridHeaderRowAtPoint({
      layout,
      point,
      renderTransaction,
    })).toBe(8);
  });

  it("does not hit worksheet headers when their chrome is hidden", () => {
    const layout = createLayout();
    const renderTransaction = buildGridRenderTransaction({
      chrome: {
        columnHeaderHeight: 0,
        rowHeaderWidth: 0,
      },
      freeze: { frozenColumns: 1, frozenRows: 1 },
      layout,
      viewport: {
        height: 240,
        scrollLeft: DEFAULT_COL_WIDTH,
        scrollTop: DEFAULT_ROW_HEIGHT,
        width: 420,
      },
    });

    expect(renderTransaction.columnHeaderPanes).toHaveLength(0);
    expect(renderTransaction.rowHeaderPanes).toHaveLength(0);
    expect(hitTestGridHeader({
      layout,
      point: { x: 4, y: 4 },
      renderTransaction,
    })).toBeNull();
  });

  it("resolves header drag axes independently from the opposite pointer coordinate", () => {
    const layout = createLayout();
    const renderTransaction = createTransaction({
      freeze: { frozenColumns: 1, frozenRows: 1 },
      scrollLeft: DEFAULT_COL_WIDTH * 3,
      scrollTop: DEFAULT_ROW_HEIGHT * 2,
    });

    expect(getGridHeaderColumnAtPoint({
      clampToGrid: true,
      layout,
      point: { x: chrome.rowHeaderWidth + DEFAULT_COL_WIDTH + 40, y: 800 },
      renderTransaction,
      viewport: {
        scrollLeft: DEFAULT_COL_WIDTH * 4,
        scrollTop: DEFAULT_ROW_HEIGHT * 5,
      },
    })).toBe(5);

    expect(getGridHeaderRowAtPoint({
      clampToGrid: true,
      layout,
      point: { x: 900, y: chrome.columnHeaderHeight + DEFAULT_ROW_HEIGHT + 8 },
      renderTransaction,
      viewport: {
        scrollLeft: DEFAULT_COL_WIDTH * 4,
        scrollTop: DEFAULT_ROW_HEIGHT * 5,
      },
    })).toBe(6);
  });
});
