import { describe, expect, it } from "vitest";
import { createGridRuntimeRepaintController } from "../grid-runtime-repaint";

describe("grid runtime repaint controller", () => {
  it("coalesces scheduled repaint requests and supports manual flush", () => {
    const callbacks: (() => void)[] = [];
    let cancelCount = 0;
    let paintCount = 0;
    const controller = createGridRuntimeRepaintController({
      canRepaint: () => true,
      repaint: () => {
        paintCount += 1;
        return true;
      },
      scheduleRepaint: (callback) => {
        callbacks.push(callback);
        return () => {
          cancelCount += 1;
        };
      },
    });

    expect(controller.requestRepaint()).toBe(true);
    expect(controller.requestRepaint()).toBe(true);
    expect(callbacks).toHaveLength(1);
    expect(paintCount).toBe(0);

    callbacks[0]?.();

    expect(paintCount).toBe(1);
    expect(cancelCount).toBe(0);

    expect(controller.requestRepaint()).toBe(true);
    expect(callbacks).toHaveLength(2);
    expect(controller.flushScheduledRepaint()).toBe(true);
    expect(cancelCount).toBe(1);
    expect(paintCount).toBe(2);
  });

  it("does not queue or paint when repainting is unavailable", () => {
    const callbacks: (() => void)[] = [];
    const controller = createGridRuntimeRepaintController({
      canRepaint: () => false,
      repaint: () => true,
      scheduleRepaint: (callback) => {
        callbacks.push(callback);
        return () => undefined;
      },
    });

    expect(controller.requestRepaint()).toBe(false);
    expect(controller.repaint()).toBe(false);
    expect(callbacks).toHaveLength(0);
  });

  it("cancels pending scheduled repaint work", () => {
    let cancelCount = 0;
    let paintCount = 0;
    const controller = createGridRuntimeRepaintController({
      canRepaint: () => true,
      repaint: () => {
        paintCount += 1;
        return true;
      },
      scheduleRepaint: () => () => {
        cancelCount += 1;
      },
    });

    expect(controller.requestRepaint()).toBe(true);
    controller.cancelScheduledRepaint();

    expect(cancelCount).toBe(1);
    expect(controller.flushScheduledRepaint()).toBe(false);
    expect(paintCount).toBe(0);
  });
});
