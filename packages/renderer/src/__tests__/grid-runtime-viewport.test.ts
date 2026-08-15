import { describe, expect, it } from "vitest";
import type {
  GridRuntimeEventListener,
  GridRuntimeEventListenerOptions,
  GridRuntimeEventTarget,
} from "../grid-runtime-event-target";
import { createGridRuntimeViewportController } from "../grid-runtime-viewport";
import { updateGridViewportSize } from "../grid-viewport-state";

describe("grid runtime viewport controller", () => {
  it("measures the root viewport and tracks fallback size", () => {
    const root = createTestViewportRoot({
      height: 180,
      width: 320,
    });
    const controller = createGridRuntimeViewportController({
      getRootElement: () => root,
      getViewportFallbackSize: () => ({
        height: 456,
        width: 123,
      }),
    });

    expect(controller.measureViewportSize()).toEqual({
      height: 180,
      width: 320,
    });
    expect(controller.getViewportFallbackSize()).toEqual({
      height: 456,
      width: 123,
    });
  });

  it("applies measured sizes, binds resize, and can suppress change notifications", () => {
    const windowTarget = new TestEventTarget();
    const root = createTestViewportRoot({
      height: 180,
      width: 320,
    });
    const controller = createGridRuntimeViewportController({
      getGlobalEventTarget: (target) =>
        target === "window" ? windowTarget : null,
      getRootElement: () => root,
    });
    let viewportChanges = 0;
    const sizeController = {
      applySize: (size: { height: number; width: number }) => {
        controller.updateViewportState((current) =>
          updateGridViewportSize(current, size),
        );
      },
    };

    controller.setViewportChangeListener(() => {
      viewportChanges += 1;
    });
    controller.attachSizeController({
      controller: sizeController,
    });

    expect(controller.getViewportState()).toEqual({
      height: 180,
      scrollLeft: 0,
      scrollTop: 0,
      width: 320,
    });
    expect(viewportChanges).toBe(1);
    expect(windowTarget.listenerCount("resize")).toBe(1);

    root.setSize({
      height: 240,
      width: 480,
    });
    windowTarget.dispatch("resize");

    expect(controller.getViewportState()).toMatchObject({
      height: 240,
      width: 480,
    });
    expect(viewportChanges).toBe(2);

    root.setSize({
      height: 300,
      width: 600,
    });
    controller.applyMeasuredViewportSize(sizeController, {
      notify: false,
    });

    expect(controller.getViewportState()).toMatchObject({
      height: 300,
      width: 600,
    });
    expect(viewportChanges).toBe(2);
  });

  it("unbinds resize listeners when the size controller changes or is disposed", () => {
    const windowTarget = new TestEventTarget();
    const root = createTestViewportRoot({
      height: 180,
      width: 320,
    });
    const controller = createGridRuntimeViewportController({
      getGlobalEventTarget: (target) =>
        target === "window" ? windowTarget : null,
      getRootElement: () => root,
    });
    const sizeController = {
      applySize: () => undefined,
    };

    controller.attachSizeController({
      controller: sizeController,
    });
    expect(windowTarget.listenerCount("resize")).toBe(1);

    controller.attachSizeController({
      controller: null,
    });
    expect(windowTarget.listenerCount("resize")).toBe(0);

    controller.attachSizeController({
      controller: sizeController,
    });
    expect(windowTarget.listenerCount("resize")).toBe(1);

    controller.dispose();
    expect(windowTarget.listenerCount("resize")).toBe(0);
    expect(controller.getViewportState()).toEqual({
      height: 0,
      scrollLeft: 0,
      scrollTop: 0,
      width: 0,
    });
  });
});

interface TestViewportRoot {
  getBoundingClientRect: () => {
    height: number;
    width: number;
  };
  setSize: (size: { height: number; width: number }) => void;
}

function createTestViewportRoot(
  initialSize: { height: number; width: number },
): TestViewportRoot {
  let size = initialSize;
  return {
    getBoundingClientRect: () => size,
    setSize: (nextSize) => {
      size = nextSize;
    },
  };
}

class TestEventTarget implements GridRuntimeEventTarget {
  private readonly listeners = new Map<string, Set<GridRuntimeEventListener>>();

  addEventListener(
    type: string,
    listener: GridRuntimeEventListener,
    _options?: GridRuntimeEventListenerOptions,
  ): void {
    let listeners = this.listeners.get(type);
    if (!listeners) {
      listeners = new Set();
      this.listeners.set(type, listeners);
    }
    listeners.add(listener);
  }

  removeEventListener(
    type: string,
    listener: GridRuntimeEventListener,
    _options?: GridRuntimeEventListenerOptions,
  ): void {
    this.listeners.get(type)?.delete(listener);
  }

  dispatch(type: string): void {
    for (const listener of this.listeners.get(type) ?? []) {
      listener({});
    }
  }

  listenerCount(type: string): number {
    return this.listeners.get(type)?.size ?? 0;
  }
}
