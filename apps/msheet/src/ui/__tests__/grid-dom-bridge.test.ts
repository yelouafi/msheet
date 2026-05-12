// @vitest-environment jsdom

import { describe, expect, it, vi } from "vitest";
import {
  applyGridRootScrollElementCommand,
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

  it("applies renderer scroll commands to the DOM scroll host", () => {
    const host = {
      scrollLeft: 12,
      scrollTop: 24,
    };
    const scrollController = {
      onScroll: vi.fn(),
    };

    applyGridRootScrollElementCommand({
      command: {
        scroll: {
          scrollLeft: 48,
          scrollTop: 96,
        },
        type: "apply-scroll",
      },
      host,
      scrollController,
    });

    expect(host).toEqual({
      scrollLeft: 48,
      scrollTop: 96,
    });
    expect(scrollController.onScroll).toHaveBeenCalledWith({
      scrollLeft: 48,
      scrollTop: 96,
    });
  });

  it("ignores empty renderer scroll commands", () => {
    const host = {
      scrollLeft: 12,
      scrollTop: 24,
    };
    const scrollController = {
      onScroll: vi.fn(),
    };

    applyGridRootScrollElementCommand({
      command: {
        type: "none",
      },
      host,
      scrollController,
    });

    expect(host).toEqual({
      scrollLeft: 12,
      scrollTop: 24,
    });
    expect(scrollController.onScroll).not.toHaveBeenCalled();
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
