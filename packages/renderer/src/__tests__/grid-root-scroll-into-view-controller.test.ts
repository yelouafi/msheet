import { describe, expect, it } from "vitest";
import {
  createGridRootScrollIntoViewController,
  resolveGridRootScrollIntoView,
} from "../grid-root-scroll-into-view-controller";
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

describe("grid root scroll into view controller", () => {
  it("resolves a visible target to the current scroll", () => {
    expect(resolveGridRootScrollIntoView({
      chrome,
      currentScroll: {
        scrollLeft: 10,
        scrollTop: 20,
      },
      freeze,
      model: createScrollModel(),
      targetRect: {
        height: 24,
        left: 120,
        top: 80,
        width: 64,
      },
    })).toEqual({
      scrollLeft: 10,
      scrollTop: 20,
    });
  });

  it("resolves a target past the viewport to a reveal scroll", () => {
    expect(resolveGridRootScrollIntoView({
      chrome,
      currentScroll: {
        scrollLeft: 0,
        scrollTop: 0,
      },
      freeze,
      model: createScrollModel(),
      targetRect: {
        height: 40,
        left: 300,
        top: 200,
        width: 80,
      },
    })).toEqual({
      scrollLeft: 110,
      scrollTop: 84,
    });
  });

  it("keeps frozen-axis targets pinned", () => {
    expect(resolveGridRootScrollIntoView({
      chrome,
      currentScroll: {
        scrollLeft: 60,
        scrollTop: 72,
      },
      freeze,
      model: createScrollModel(),
      targetRect: {
        height: 24,
        left: 40,
        top: 24,
        width: 64,
      },
    })).toEqual({
      scrollLeft: 60,
      scrollTop: 72,
    });
  });

  it("resolves reveal intent into a renderer scroll command", () => {
    const controller = createGridRootScrollIntoViewController({
      chrome,
      freeze,
      getScrollModel: createScrollModel,
    });

    expect(controller.resolveScrollIntoViewCommand({
      currentScroll: {
        scrollLeft: 0,
        scrollTop: 0,
      },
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

  it("uses the provided viewport size when resolving commands", () => {
    const controller = createGridRootScrollIntoViewController({
      chrome,
      freeze,
      getScrollModel: createScrollModel,
    });

    expect(controller.resolveScrollIntoViewCommand({
      currentScroll: {
        scrollLeft: 0,
        scrollTop: 0,
      },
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
});
