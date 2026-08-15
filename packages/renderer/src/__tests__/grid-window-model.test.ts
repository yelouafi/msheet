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
