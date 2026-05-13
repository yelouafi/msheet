import { buildGridLayoutMetrics } from "@msheet/grid-layout";
import { describe, expect, it } from "vitest";
import { createGridWindowRuntimeController } from "../grid-window-runtime-controller";
import type { GridViewportState } from "../grid-viewport-state";

const chrome = {
  columnHeaderHeight: 24,
  rowHeaderWidth: 50,
};

describe("grid window runtime controller", () => {
  it("owns window model and scroll controller composition", () => {
    const layout = buildGridLayoutMetrics({
      cols: 5,
      defaultColumnWidth: 100,
      defaultRowHeight: 24,
      rows: 5,
    });
    let viewport: GridViewportState = {
      height: 100,
      scrollLeft: 0,
      scrollTop: 0,
      width: 120,
    };
    const controller = createGridWindowRuntimeController({
      chrome,
      getViewportState: () => viewport,
      layout,
      updateViewportState: (update) => {
        viewport = update(viewport);
      },
    });

    expect(controller.scrollContentSize).toEqual({
      height: 144,
      width: 550,
    });
    expect(controller.createWindowModel({
      cols: 5,
      rows: 5,
      viewport,
    }).viewport).toEqual(viewport);
    expect(controller.getRootScrollModel().maxScrollLeft).toBe(430);

    controller.scrollController.onScroll({
      scrollLeft: 999,
      scrollTop: 999,
    });

    expect(viewport).toMatchObject({
      scrollLeft: 430,
      scrollTop: 44,
    });
    expect(controller.virtualScrollController.getCurrentScroll()).toEqual({
      scrollLeft: 430,
      scrollTop: 44,
    });
  });

  it("applies measured viewport sizes through the root viewport controller", () => {
    const layout = buildGridLayoutMetrics({
      cols: 2,
      defaultColumnWidth: 100,
      defaultRowHeight: 24,
      rows: 2,
    });
    let viewport: GridViewportState = {
      height: 0,
      scrollLeft: 0,
      scrollTop: 0,
      width: 0,
    };
    const controller = createGridWindowRuntimeController({
      chrome,
      getViewportState: () => viewport,
      layout,
      updateViewportState: (update) => {
        viewport = update(viewport);
      },
    });

    controller.rootViewportController.applySize({
      height: 120,
      width: 180,
    });

    expect(viewport).toMatchObject({
      height: 120,
      width: 180,
    });
    expect(controller.createWindowModel({
      cols: 2,
      rows: 2,
      viewport,
    }).renderTransaction.viewport).toEqual(viewport);
  });
});
