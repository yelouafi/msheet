import { describe, expect, it } from "vitest";
import { buildGridLayoutMetrics } from "@msheet/grid-layout";
import {
  createGridSplitPaneViewModel,
  getGridSplitPaneAtPoint,
  hitTestGridSplitPaneBar,
  resolveGridSplitPaneDragRatio,
} from "../split-pane-view-model";
import {
  buildGridRenderTransaction,
  getSheetPointFromSurfacePoint,
} from "../transaction";
import { getSheetOverlayHostLocalRect } from "../sheet-overlay-view-model";

const chrome = {
  columnHeaderHeight: 24,
  rowHeaderWidth: 50,
};

const surface = {
  height: 276,
  left: 50,
  top: 24,
  width: 450,
};

describe("split pane view model", () => {
  it("derives four clipped panes and draggable bar geometry", () => {
    const model = createGridSplitPaneViewModel({
      activePaneId: "bottom-right",
      preference: {
        horizontalRatio: 0.5,
        verticalRatio: 0.4,
      },
      scrolls: {
        "bottom-right": { scrollLeft: 600, scrollTop: 400 },
      },
      sheetSurfaceRect: surface,
    });

    expect(model.enabled).toBe(true);
    expect(model.activePaneId).toBe("bottom-right");
    expect(model.panes.map((pane) => pane.id)).toEqual([
      "top-left",
      "top-right",
      "bottom-left",
      "bottom-right",
    ]);
    expect(model.bars).toHaveLength(2);
    expect(model.bars.find((bar) => bar.axis === "vertical")?.rect).toEqual({
      height: 300,
      left: 227,
      top: 0,
      width: 6,
    });
    expect(model.bars.find((bar) => bar.axis === "horizontal")?.rect).toEqual({
      height: 6,
      left: 0,
      top: 159,
      width: 500,
    });
    expect(model.panes[0]?.rect).toEqual({
      height: 135,
      left: 50,
      top: 24,
      width: 177,
    });
    expect(getGridSplitPaneAtPoint(model, { x: 490, y: 290 })?.id)
      .toBe("bottom-right");
    expect(hitTestGridSplitPaneBar(model, { x: 229, y: 50 })?.axis)
      .toBe("vertical");
    expect(hitTestGridSplitPaneBar(model, { x: 229, y: 10 })?.axis)
      .toBe("vertical");
    expect(hitTestGridSplitPaneBar(model, { x: 20, y: 161 })?.axis)
      .toBe("horizontal");
  });

  it("clamps bar dragging and removes an axis at the surface edge", () => {
    expect(resolveGridSplitPaneDragRatio({
      axis: "vertical",
      point: { x: 320, y: 40 },
      surfaceRect: surface,
    })).toBeCloseTo(0.6);
    expect(resolveGridSplitPaneDragRatio({
      axis: "horizontal",
      point: { x: 100, y: 25 },
      surfaceRect: surface,
    })).toBeNull();
  });
});

describe("split pane render transaction", () => {
  const layout = buildGridLayoutMetrics({
    cols: 30,
    defaultColumnWidth: 100,
    defaultRowHeight: 20,
    rows: 100,
  });

  it("builds independently scrolled pane windows, headers, and hit-test mapping", () => {
    const transaction = buildGridRenderTransaction({
      chrome,
      layout,
      splitPane: {
        activePaneId: "bottom-right",
        preference: {
          horizontalRatio: 0.5,
          verticalRatio: 0.5,
        },
        scrolls: {
          "top-left": { scrollLeft: 0, scrollTop: 0 },
          "top-right": { scrollLeft: 500, scrollTop: 0 },
          "bottom-left": { scrollLeft: 0, scrollTop: 300 },
          "bottom-right": { scrollLeft: 500, scrollTop: 300 },
        },
      },
      viewport: {
        height: 300,
        scrollLeft: 0,
        scrollTop: 0,
        width: 500,
      },
    });

    expect(transaction.cellPanes).toHaveLength(4);
    expect(transaction.columnHeaderPanes).toHaveLength(2);
    expect(transaction.rowHeaderPanes).toHaveLength(2);
    expect(transaction.cellPanes.find((pane) => pane.splitPaneId === "bottom-right"))
      .toMatchObject({
        sheetViewport: {
          left: 500,
          top: 300,
        },
      });
    const bottomRight = transaction.cellPanes.find(
      (pane) => pane.splitPaneId === "bottom-right",
    )!;
    expect(getSheetPointFromSurfacePoint(
      transaction,
      bottomRight.viewportRect.left - transaction.sheetSurfaceRect.left + 10,
      bottomRight.viewportRect.top - transaction.sheetSurfaceRect.top + 10,
    )).toEqual({ x: 510, y: 310 });
  });

  it("places the DOM editor overlay in the active pane", () => {
    const transaction = buildGridRenderTransaction({
      chrome,
      layout,
      splitPane: {
        activePaneId: "right",
        preference: { verticalRatio: 0.5 },
        scrolls: {
          left: { scrollLeft: 0, scrollTop: 0 },
          right: { scrollLeft: 500, scrollTop: 0 },
        },
      },
      viewport: {
        height: 300,
        scrollLeft: 0,
        scrollTop: 0,
        width: 500,
      },
    });

    expect(getSheetOverlayHostLocalRect(transaction, {
      rect: { height: 20, left: 500, top: 0, width: 100 },
    })).toEqual({
      height: 20,
      left: 228,
      top: 0,
      width: 100,
    });
  });

  it("suppresses split panes when durable frozen panes are active", () => {
    const transaction = buildGridRenderTransaction({
      chrome,
      freeze: { frozenColumns: 1, frozenRows: 1 },
      layout,
      splitPane: {
        preference: {
          horizontalRatio: 0.5,
          verticalRatio: 0.5,
        },
      },
      viewport: {
        height: 300,
        scrollLeft: 0,
        scrollTop: 0,
        width: 500,
      },
    });

    expect(transaction.splitPane?.enabled).toBe(false);
    expect(transaction.cellPanes.map((pane) => pane.id)).toEqual([
      "body",
      "frozen-rows",
      "frozen-columns",
      "corner",
    ]);
  });
});
