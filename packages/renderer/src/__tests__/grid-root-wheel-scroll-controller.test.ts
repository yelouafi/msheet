import { describe, expect, it } from "vitest";
import { createGridRootScrollModel } from "../grid-root-scroll-model";
import {
  createGridRootWheelScrollController,
  getGridRootWheelScrollDelta,
} from "../grid-root-wheel-scroll-controller";

function createScrollModel() {
  return createGridRootScrollModel({
    contentSize: {
      height: 1000,
      width: 1200,
    },
    viewportSize: {
      height: 250,
      width: 400,
    },
  });
}

describe("grid root wheel scroll controller", () => {
  it("resolves pixel wheel deltas through the scroll model", () => {
    const controller = createGridRootWheelScrollController({
      getScrollModel: createScrollModel,
    });

    expect(controller.resolveWheelScroll({
      currentScroll: {
        scrollLeft: 20,
        scrollTop: 30,
      },
      wheel: {
        deltaMode: "pixel",
        deltaX: 12,
        deltaY: 48,
      },
    })).toEqual({
      scrollLeft: 32,
      scrollTop: 78,
    });
  });

  it("maps shift vertical wheel deltas to horizontal scroll", () => {
    expect(getGridRootWheelScrollDelta({
      model: createScrollModel(),
      wheel: {
        deltaMode: "pixel",
        deltaX: 0,
        deltaY: 80,
        shiftKey: true,
      },
    })).toEqual({
      deltaLeft: 80,
      deltaTop: 0,
    });
  });

  it("normalizes line and page wheel deltas", () => {
    const model = createScrollModel();

    expect(getGridRootWheelScrollDelta({
      lineHeight: 24,
      model,
      wheel: {
        deltaMode: "line",
        deltaX: 2,
        deltaY: 3,
      },
    })).toEqual({
      deltaLeft: 48,
      deltaTop: 72,
    });
    expect(getGridRootWheelScrollDelta({
      model,
      pageScrollRatio: 0.5,
      wheel: {
        deltaMode: "page",
        deltaX: 1,
        deltaY: 1,
      },
    })).toEqual({
      deltaLeft: 200,
      deltaTop: 125,
    });
  });

  it("clamps wheel deltas into the valid scroll range", () => {
    const controller = createGridRootWheelScrollController({
      getScrollModel: createScrollModel,
    });

    expect(controller.resolveWheelScroll({
      currentScroll: {
        scrollLeft: 790,
        scrollTop: 740,
      },
      wheel: {
        deltaX: 100,
        deltaY: 100,
      },
    })).toEqual({
      scrollLeft: 800,
      scrollTop: 750,
    });
  });

  it("resolves wheel deltas into an apply scroll command", () => {
    const controller = createGridRootWheelScrollController({
      getScrollModel: createScrollModel,
    });

    expect(controller.resolveWheelScrollCommand({
      currentScroll: {
        scrollLeft: 20,
        scrollTop: 30,
      },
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

  it("resolves clamped no-op wheel deltas into no command", () => {
    const controller = createGridRootWheelScrollController({
      getScrollModel: createScrollModel,
    });

    expect(controller.resolveWheelScrollCommand({
      currentScroll: {
        scrollLeft: 0,
        scrollTop: 0,
      },
      wheel: {
        deltaX: -100,
        deltaY: -100,
      },
    })).toEqual({
      type: "none",
    });
  });
});
