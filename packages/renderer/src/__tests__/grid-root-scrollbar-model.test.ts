import { describe, expect, it } from "vitest";
import {
  createGridRootScrollbarModel,
  createGridRootScrollbarThumbDragCommand,
  hitTestGridRootScrollbar,
  resolveGridRootScrollbarThumbDragScroll,
} from "../grid-root-scrollbar-model";
import { createGridRootScrollModel } from "../grid-root-scroll-model";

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

describe("grid root scrollbar model", () => {
  it("creates renderer-owned track and thumb geometry", () => {
    const model = createGridRootScrollbarModel({
      model: createScrollModel(),
      scroll: {
        scrollLeft: 200,
        scrollTop: 100,
      },
    });

    expect(model.corner).toEqual({
      height: 12,
      left: 388,
      top: 238,
      width: 12,
    });
    expect(model.horizontal?.track).toEqual({
      height: 12,
      left: 0,
      top: 238,
      width: 388,
    });
    expect(model.horizontal?.thumbLength).toBeCloseTo(129.333333);
    expect(model.horizontal?.thumbOffset).toBeCloseTo(64.666667);
    expect(model.horizontal?.thumb.left).toBeCloseTo(64.666667);
    expect(model.vertical?.track).toEqual({
      height: 238,
      left: 388,
      top: 0,
      width: 12,
    });
    expect(model.vertical?.thumbLength).toBeCloseTo(59.5);
    expect(model.vertical?.thumbOffset).toBeCloseTo(23.8);
    expect(model.vertical?.thumb.top).toBeCloseTo(23.8);
  });

  it("omits scrollbars when content fits the viewport", () => {
    const model = createGridRootScrollbarModel({
      model: createGridRootScrollModel({
        contentSize: {
          height: 200,
          width: 300,
        },
        viewportSize: {
          height: 250,
          width: 400,
        },
      }),
      scroll: {
        scrollLeft: 0,
        scrollTop: 0,
      },
    });

    expect(model.horizontal).toBeNull();
    expect(model.vertical).toBeNull();
    expect(model.corner).toBeNull();
  });

  it("enforces a minimum thumb length", () => {
    const model = createGridRootScrollbarModel({
      minThumbLength: 32,
      model: createGridRootScrollModel({
        contentSize: {
          height: 100000,
          width: 100000,
        },
        viewportSize: {
          height: 250,
          width: 400,
        },
      }),
      scroll: {
        scrollLeft: 0,
        scrollTop: 0,
      },
    });

    expect(model.horizontal?.thumbLength).toBe(32);
    expect(model.vertical?.thumbLength).toBe(32);
  });

  it("maps thumb drag distance back to sheet scroll", () => {
    const model = createGridRootScrollbarModel({
      model: createScrollModel(),
      scroll: {
        scrollLeft: 200,
        scrollTop: 100,
      },
    });

    const nextScroll = resolveGridRootScrollbarThumbDragScroll({
      dragDelta: 20,
      scroll: {
        scrollLeft: 200,
        scrollTop: 100,
      },
      scrollbar: model.horizontal!,
    });

    expect(nextScroll.scrollLeft).toBeCloseTo(261.85567);
    expect(nextScroll.scrollTop).toBe(100);
  });

  it("hit-tests scrollbar thumbs and tracks", () => {
    const model = createGridRootScrollbarModel({
      model: createScrollModel(),
      scroll: {
        scrollLeft: 200,
        scrollTop: 100,
      },
    });

    expect(hitTestGridRootScrollbar({
      point: {
        x: 70,
        y: 244,
      },
      scrollbarModel: model,
    })).toMatchObject({
      axis: "horizontal",
      part: "thumb",
    });
    expect(hitTestGridRootScrollbar({
      point: {
        x: 20,
        y: 244,
      },
      scrollbarModel: model,
    })).toMatchObject({
      axis: "horizontal",
      part: "track",
    });
    expect(hitTestGridRootScrollbar({
      point: {
        x: 10,
        y: 10,
      },
      scrollbarModel: model,
    })).toBeNull();
  });

  it("creates no command when thumb drag has no available travel", () => {
    const model = createGridRootScrollbarModel({
      minThumbLength: 400,
      model: createScrollModel(),
      scroll: {
        scrollLeft: 0,
        scrollTop: 0,
      },
    });

    expect(createGridRootScrollbarThumbDragCommand({
      dragDelta: 20,
      scroll: {
        scrollLeft: 0,
        scrollTop: 0,
      },
      scrollbar: model.horizontal!,
    })).toEqual({
      type: "none",
    });
  });
});
