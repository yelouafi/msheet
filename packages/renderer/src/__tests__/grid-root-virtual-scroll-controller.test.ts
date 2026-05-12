import { describe, expect, it } from "vitest";
import { createGridRootVirtualScrollController } from "../grid-root-virtual-scroll-controller";
import { createGridRootScrollModel } from "../grid-root-scroll-model";

const chrome = {
  columnHeaderHeight: 24,
  rowHeaderWidth: 50,
};
const freeze = {
  height: 48,
  width: 100,
};

function createScrollModel(viewportSize = { height: 180, width: 320 }) {
  return createGridRootScrollModel({
    contentSize: {
      height: 1000,
      width: 1200,
    },
    viewportSize,
  });
}

describe("grid root virtual scroll controller", () => {
  it("resolves wheel scroll from the renderer current scroll", () => {
    const controller = createGridRootVirtualScrollController({
      chrome,
      freeze,
      getCurrentScroll: () => ({
        scrollLeft: 20,
        scrollTop: 30,
      }),
      getScrollModel: createScrollModel,
    });

    expect(controller.resolveWheelScrollCommand({
      wheel: {
        deltaX: 12,
        deltaY: 48,
      },
    })).toEqual({
      scroll: {
        scrollLeft: 32,
        scrollTop: 78,
      },
      type: "apply-scroll",
    });
  });

  it("resolves host scroll sync through the renderer scroll model", () => {
    const controller = createGridRootVirtualScrollController({
      chrome,
      freeze,
      getCurrentScroll: () => ({
        scrollLeft: 20,
        scrollTop: 30,
      }),
      getScrollModel: createScrollModel,
    });

    expect(controller.resolveHostScrollCommand({
      scroll: {
        scrollLeft: 999,
        scrollTop: -10,
      },
    })).toEqual({
      scroll: {
        scrollLeft: 880,
        scrollTop: 0,
      },
      type: "apply-scroll",
    });
  });

  it("resyncs a drifted host even when virtual scroll is already clamped", () => {
    const controller = createGridRootVirtualScrollController({
      chrome,
      freeze,
      getCurrentScroll: () => ({
        scrollLeft: 880,
        scrollTop: 0,
      }),
      getScrollModel: createScrollModel,
    });

    expect(controller.resolveHostScrollCommand({
      scroll: {
        scrollLeft: 999,
        scrollTop: -10,
      },
    })).toEqual({
      scroll: {
        scrollLeft: 880,
        scrollTop: 0,
      },
      type: "apply-scroll",
    });
  });

  it("resolves active target reveal from the renderer current scroll", () => {
    const controller = createGridRootVirtualScrollController({
      chrome,
      freeze,
      getCurrentScroll: () => ({
        scrollLeft: 0,
        scrollTop: 0,
      }),
      getScrollModel: createScrollModel,
    });

    expect(controller.resolveScrollIntoViewCommand({
      targetRect: {
        height: 40,
        left: 300,
        top: 200,
        width: 80,
      },
    })).toEqual({
      scroll: {
        scrollLeft: 110,
        scrollTop: 84,
      },
      type: "apply-scroll",
    });
  });

  it("uses viewport overrides when resolving virtual scroll commands", () => {
    const controller = createGridRootVirtualScrollController({
      chrome,
      freeze,
      getCurrentScroll: () => ({
        scrollLeft: 0,
        scrollTop: 0,
      }),
      getScrollModel: createScrollModel,
    });

    expect(controller.resolveScrollIntoViewCommand({
      targetRect: {
        height: 40,
        left: 300,
        top: 200,
        width: 80,
      },
      viewportSize: {
        height: 300,
        width: 500,
      },
    })).toEqual({
      type: "none",
    });
  });

  it("exposes renderer-owned scrollbar geometry", () => {
    const controller = createGridRootVirtualScrollController({
      chrome,
      freeze,
      getCurrentScroll: () => ({
        scrollLeft: 200,
        scrollTop: 100,
      }),
      getScrollModel: createScrollModel,
    });
    const scrollbarModel = controller.getScrollbarModel();

    expect(scrollbarModel.horizontal?.axis).toBe("horizontal");
    expect(scrollbarModel.vertical?.axis).toBe("vertical");
    expect(scrollbarModel.corner).toEqual({
      height: 12,
      left: 308,
      top: 168,
      width: 12,
    });
  });

  it("resolves scrollbar thumb drag commands from a drag start scroll", () => {
    const controller = createGridRootVirtualScrollController({
      chrome,
      freeze,
      getCurrentScroll: () => ({
        scrollLeft: 200,
        scrollTop: 100,
      }),
      getScrollModel: createScrollModel,
    });

    const command = controller.resolveScrollbarThumbDragCommand({
      axis: "horizontal",
      dragDelta: 20,
      startScroll: {
        scrollLeft: 200,
        scrollTop: 100,
      },
    });

    expect(command.type).toBe("apply-scroll");
    if (command.type === "apply-scroll") {
      expect(command.scroll.scrollLeft).toBeCloseTo(277.922078);
      expect(command.scroll.scrollTop).toBe(100);
    }
  });
});
