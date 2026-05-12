import { describe, expect, it } from "vitest";
import {
  createGridRootViewportController,
  type GridRootViewportStateUpdate,
} from "../grid-root-viewport-controller";
import { createGridRootScrollModel } from "../grid-root-scroll-model";
import type { GridViewportState } from "../grid-viewport-state";

describe("grid root viewport controller", () => {
  it("applies scroll and size snapshots through viewport state transactions", () => {
    let viewport: GridViewportState = {
      height: 0,
      scrollLeft: 0,
      scrollTop: 0,
      width: 0,
    };
    const controller = createGridRootViewportController({
      updateViewportState: (update: GridRootViewportStateUpdate) => {
        viewport = update(viewport);
      },
    });

    controller.applySize({
      height: 180,
      width: 320,
    });
    controller.applyScroll({
      scrollLeft: 48,
      scrollTop: 96,
    });

    expect(viewport).toEqual({
      height: 180,
      scrollLeft: 48,
      scrollTop: 96,
      width: 320,
    });
  });

  it("keeps the viewport reference when a snapshot does not change state", () => {
    const viewport: GridViewportState = {
      height: 180,
      scrollLeft: 48,
      scrollTop: 96,
      width: 320,
    };
    let current = viewport;
    const controller = createGridRootViewportController({
      updateViewportState: (update) => {
        current = update(current);
      },
    });

    controller.applySize({
      height: 180,
      width: 320,
    });
    controller.applyScroll({
      scrollLeft: 48,
      scrollTop: 96,
    });

    expect(current).toBe(viewport);
  });

  it("clamps scroll snapshots through the root scroll model", () => {
    let viewport: GridViewportState = {
      height: 180,
      scrollLeft: 0,
      scrollTop: 0,
      width: 320,
    };
    const controller = createGridRootViewportController({
      getScrollModel: (current) =>
        createGridRootScrollModel({
          contentSize: {
            height: 312,
            width: 650,
          },
          viewportSize: current,
        }),
      updateViewportState: (update) => {
        viewport = update(viewport);
      },
    });

    controller.scrollTo({
      scrollLeft: 999,
      scrollTop: -10,
    });

    expect(viewport).toMatchObject({
      scrollLeft: 330,
      scrollTop: 0,
    });
  });

  it("resolves scroll-by intents through the root scroll model", () => {
    let viewport: GridViewportState = {
      height: 180,
      scrollLeft: 300,
      scrollTop: 120,
      width: 320,
    };
    const controller = createGridRootViewportController({
      getScrollModel: (current) =>
        createGridRootScrollModel({
          contentSize: {
            height: 312,
            width: 650,
          },
          viewportSize: current,
        }),
      updateViewportState: (update) => {
        viewport = update(viewport);
      },
    });

    controller.scrollBy({
      deltaLeft: 80,
      deltaTop: -200,
    });

    expect(viewport).toMatchObject({
      scrollLeft: 330,
      scrollTop: 0,
    });
  });

  it("clamps current scroll after viewport size changes", () => {
    let viewport: GridViewportState = {
      height: 180,
      scrollLeft: 330,
      scrollTop: 132,
      width: 320,
    };
    const controller = createGridRootViewportController({
      getScrollModel: (current) =>
        createGridRootScrollModel({
          contentSize: {
            height: 312,
            width: 650,
          },
          viewportSize: current,
        }),
      updateViewportState: (update) => {
        viewport = update(viewport);
      },
    });

    controller.applySize({
      height: 260,
      width: 600,
    });

    expect(viewport).toEqual({
      height: 260,
      scrollLeft: 50,
      scrollTop: 52,
      width: 600,
    });
  });
});
