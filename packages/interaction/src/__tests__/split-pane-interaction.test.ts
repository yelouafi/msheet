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
