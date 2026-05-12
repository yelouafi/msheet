import { describe, expect, it } from "vitest";
import {
  createGridRootViewportController,
  type GridRootViewportStateUpdate,
} from "../grid-root-viewport-controller";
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
});
