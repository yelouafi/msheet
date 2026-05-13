// @vitest-environment jsdom

import { describe, expect, it, vi } from "vitest";
import {
  attachGridViewportResizeListener,
  createGridViewportMeasurementController,
  getGridViewportFallbackSize,
  getGridViewportSizeSnapshot,
} from "../grid-dom-bridge";

describe("grid DOM bridge", () => {
  it("measures the grid viewport size from a DOM host", () => {
    expect(getGridViewportSizeSnapshot(createViewportHost(320, 180))).toEqual({
      width: 320,
      height: 180,
    });
    expect(getGridViewportSizeSnapshot(null)).toBeNull();
  });

  it("creates a viewport measurement controller around a grid ref", () => {
    const gridRef: { current: HTMLElement | null } = {
      current: createViewportHost(640, 360) as unknown as HTMLElement,
    };
    const controller = createGridViewportMeasurementController({ gridRef });

    expect(controller.measureSize()).toEqual({
      width: 640,
      height: 360,
    });

    gridRef.current = null;
    expect(controller.measureSize()).toBeNull();
  });

  it("reads viewport fallback size from the browser window", () => {
    setWindowSize(1234, 567);

    expect(getGridViewportFallbackSize()).toEqual({
      width: 1234,
      height: 567,
    });
  });

  it("attaches and removes the resize listener", () => {
    const handler = vi.fn();
    const detach = attachGridViewportResizeListener(handler);

    window.dispatchEvent(new Event("resize"));
    detach();
    window.dispatchEvent(new Event("resize"));

    expect(handler).toHaveBeenCalledTimes(1);
  });

});

function createViewportHost(width: number, height: number) {
  return {
    getBoundingClientRect: () => ({
      width,
      height,
    }),
  };
}

function setWindowSize(width: number, height: number) {
  Object.defineProperty(window, "innerWidth", {
    configurable: true,
    value: width,
  });
  Object.defineProperty(window, "innerHeight", {
    configurable: true,
    value: height,
  });
}
