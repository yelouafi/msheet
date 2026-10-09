import { describe, expect, it } from "vitest";
import { SplitPaneInteractionController } from "../split-pane-interaction";

describe("SplitPaneInteractionController", () => {
  it("normalizes a split-bar pointer drag into ratio commands", () => {
    const controller = new SplitPaneInteractionController();

    expect(controller.handle({
      axis: "vertical",
      kind: "beginSplitPaneDrag",
      pointerId: 7,
    })).toEqual({ command: null, handled: true });
    expect(controller.handle({
      kind: "moveSplitPaneDrag",
      pointerId: 7,
      ratio: 0.64,
    })).toEqual({
      command: {
        axis: "vertical",
        kind: "setSplitPaneRatio",
        ratio: 0.64,
      },
      handled: true,
    });
    expect(controller.handle({
      kind: "endSplitPaneDrag",
      pointerId: 7,
    })).toEqual({ command: null, handled: true });
    expect(controller.getState()).toBeNull();
  });

  it("ignores unrelated pointers and uses null to remove a split at an edge", () => {
    const controller = new SplitPaneInteractionController();
    controller.handle({
      axis: "horizontal",
      kind: "beginSplitPaneDrag",
      pointerId: 3,
    });

    expect(controller.handle({
      kind: "moveSplitPaneDrag",
      pointerId: 4,
      ratio: 0.3,
    }).handled).toBe(false);
    expect(controller.handle({
      kind: "moveSplitPaneDrag",
      pointerId: 3,
      ratio: null,
    }).command).toEqual({
      axis: "horizontal",
      kind: "setSplitPaneRatio",
      ratio: null,
    });
  });
});

describe("SplitPaneInteractionController ratio bounds and lifecycle", () => {
  function begun(pointerId = 1) {
    const controller = new SplitPaneInteractionController();
    controller.handle({axis: "vertical", kind: "beginSplitPaneDrag", pointerId});
    return controller;
  }
  const ratioFor = (controller: SplitPaneInteractionController, ratio: number | null) =>
    controller.handle({kind: "moveSplitPaneDrag", pointerId: 1, ratio}).command?.ratio;

  it("clamps ratios outside [0, 1] and keeps in-range edges exact", () => {
    const controller = begun();
    expect(ratioFor(controller, -0.4)).toBe(0);
    expect(ratioFor(controller, 1.7)).toBe(1);
    expect(ratioFor(controller, 0)).toBe(0);
    expect(ratioFor(controller, 1)).toBe(1);
    expect(ratioFor(controller, 0.25)).toBe(0.25);
  });

  it("maps non-finite ratios to null (remove the split)", () => {
    const controller = begun();
    expect(ratioFor(controller, NaN)).toBeNull();
    expect(ratioFor(controller, Infinity)).toBeNull();
    expect(ratioFor(controller, -Infinity)).toBeNull();
  });

  it("ends and cancels only for the owning pointer, then ignores further moves", () => {
    const controller = begun();
    expect(controller.handle({kind: "cancelSplitPaneDrag", pointerId: 2})).toEqual({command: null, handled: false});
    expect(controller.handle({kind: "endSplitPaneDrag", pointerId: 2})).toEqual({command: null, handled: false});
    expect(controller.getState()).toEqual({axis: "vertical", pointerId: 1});
    expect(controller.handle({kind: "cancelSplitPaneDrag", pointerId: 1})).toEqual({command: null, handled: true});
    expect(controller.getState()).toBeNull();
    expect(controller.handle({kind: "moveSplitPaneDrag", pointerId: 1, ratio: 0.5})).toEqual({command: null, handled: false});
    expect(controller.handle({kind: "cancelSplitPaneDrag", pointerId: 1})).toEqual({command: null, handled: false});
  });
});
