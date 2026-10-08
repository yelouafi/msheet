import { buildGridLayoutMetrics } from "@msheet/grid-layout";
import { describe, expect, it } from "vitest";
import {
  createGridFallbackWindow,
  createGridWindowModel,
  getPrimaryGridVisibleWindow,
  resolveGridWindowViewport,
} from "../grid-window-model";

function createLayout() {
  return buildGridLayoutMetrics({
    cols: 5,
    defaultColumnWidth: 100,
    defaultRowHeight: 24,
    rows: 5,
  });
}

describe("grid window model", () => {
  it("uses the active split pane for scrollbar limits and offsets while retaining root tracks", () => {
    const layout = buildGridLayoutMetrics({cols: 30, rows: 100, defaultColumnWidth: 100, defaultRowHeight: 24});
    const input = {layout, rows: 100, cols: 30, chrome: {rowHeaderWidth: 50, columnHeaderHeight: 24},
      viewport: {width: 800, height: 600, scrollLeft: 7, scrollTop: 9}};
    const preference = {horizontalRatio: 0.3, verticalRatio: 0.7};
    for (const activePaneId of ["top-left", "bottom-right"] as const) {
      const splitPane = {preference, activePaneId, scrolls: {[activePaneId]: {scrollLeft: 900, scrollTop: 600}}};
      const model = createGridWindowModel({...input, splitPane});
      const pane = model.renderTransaction.cellPanes.find(pane => pane.splitPaneId === activePaneId)!;
      expect(model.scrollbarModel.horizontal!.maxScroll).toBeCloseTo(layout.width - pane.sheetViewport.width);
      expect(model.scrollbarModel.vertical!.maxScroll).toBeCloseTo(layout.height - pane.sheetViewport.height);
      expect(model.scrollbarModel.horizontal!.scrollOffset).toBe(900);
      expect(model.scrollbarModel.vertical!.scrollOffset).toBe(600);
      expect(model.scrollbarModel.horizontal!.track.top).toBe(600 - model.scrollbarModel.thickness);
      expect(model.scrollbarModel.vertical!.track.left).toBe(800 - model.scrollbarModel.thickness);
      const end = createGridWindowModel({...input, splitPane: {...splitPane, scrolls: {[activePaneId]: {
        scrollLeft: model.scrollbarModel.horizontal!.maxScroll, scrollTop: model.scrollbarModel.vertical!.maxScroll}}}});
      const endPane = end.renderTransaction.cellPanes.find(pane => pane.splitPaneId === activePaneId)!;
      expect(endPane.sheetViewport.left + endPane.sheetViewport.width).toBeCloseTo(layout.width);
      expect(endPane.sheetViewport.top + endPane.sheetViewport.height).toBeCloseTo(layout.height);
      expect(end.visibleWindow.colEnd).toBe(29);
      expect(end.visibleWindow.rowEnd).toBe(99);
    }
  });

  it("ignores split scroll state when freezing or a small viewport suppresses the split", () => {
    const input = {layout: createLayout(), rows: 5, cols: 5, chrome: {rowHeaderWidth: 50, columnHeaderHeight: 24},
      viewport: {width: 320, height: 180, scrollLeft: 30, scrollTop: 0}};
    const splitPane = {preference: {verticalRatio: 0.5}, activePaneId: "right" as const,
      scrolls: {right: {scrollLeft: 400, scrollTop: 100}}};
    for (const extra of [{freeze: {frozenColumns: 1, frozenRows: 0}}, {viewport: {...input.viewport, width: 180}}]) {
      const normal = createGridWindowModel({...input, ...extra});
      const split = createGridWindowModel({...input, ...extra, splitPane});
      expect(split.renderTransaction.splitPane?.enabled).toBe(false);
      expect(split.scrollbarModel).toEqual(normal.scrollbarModel);
    }
  });

  it("keeps a measured viewport object when no fallback is needed", () => {
    const viewport = {
      scrollLeft: 12,
      scrollTop: 24,
      width: 320,
      height: 180,
    };

    expect(resolveGridWindowViewport({
      fallbackSize: {
        width: 640,
        height: 360,
      },
      viewport,
    })).toBe(viewport);
  });

  it("fills missing viewport dimensions from fallback size", () => {
    expect(resolveGridWindowViewport({
      fallbackSize: {
        width: 640,
        height: 360,
      },
      viewport: {
        scrollLeft: 12,
        scrollTop: 24,
        width: 0,
        height: 0,
      },
    })).toEqual({
      scrollLeft: 12,
      scrollTop: 24,
      width: 640,
      height: 360,
    });
  });

  it("builds a render transaction and exposes the primary body window", () => {
    const model = createGridWindowModel({
      chrome: {
        columnHeaderHeight: 24,
        rowHeaderWidth: 50,
      },
      cols: 5,
      fallbackSize: {
        width: 320,
        height: 180,
      },
      layout: createLayout(),
      rows: 5,
      viewport: {
        scrollLeft: 30,
        scrollTop: 48,
        width: 0,
        height: 0,
      },
    });
    const bodyWindow = getPrimaryGridVisibleWindow(model.renderTransaction);

    expect(model.viewport).toEqual({
      scrollLeft: 30,
      scrollTop: 48,
      width: 320,
      height: 180,
    });
    expect(model.renderTransaction.viewport).toEqual(model.viewport);
    expect(model.scrollbarModel.horizontal?.axis).toBe("horizontal");
    expect(model.scrollbarModel.vertical).toBeNull();
    expect(model.visibleWindow).toEqual(bodyWindow);
  });

  it("uses a full-sheet fallback window when no pane is visible", () => {
    expect(createGridWindowModel({
      chrome: {
        columnHeaderHeight: 24,
        rowHeaderWidth: 50,
      },
      cols: 5,
      layout: createLayout(),
      rows: 5,
      viewport: {
        scrollLeft: 0,
        scrollTop: 0,
        width: 0,
        height: 0,
      },
    }).visibleWindow).toEqual({
      rowStart: 0,
      rowEnd: 4,
      colStart: 0,
      colEnd: 4,
    });
  });

  it("creates the historical non-empty fallback window for empty sheets", () => {
    expect(createGridFallbackWindow({
      cols: 0,
      rows: 0,
    })).toEqual({
      rowStart: 0,
      rowEnd: 0,
      colStart: 0,
      colEnd: 0,
    });
  });
});
