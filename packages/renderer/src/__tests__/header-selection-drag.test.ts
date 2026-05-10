import { describe, expect, it } from "vitest";
import {
  createGridHeaderSelectionDragController,
  createGridHeaderSelectionDragModel,
  updateGridHeaderSelectionDragModel,
} from "../header-selection-drag";

describe("header selection drag", () => {
  it("creates column and row extension intents from matching targets", () => {
    expect(updateGridHeaderSelectionDragModel({
      model: createGridHeaderSelectionDragModel("column"),
      target: { axis: "column", col: 3 },
    })).toEqual({
      axis: "column",
      intent: {
        col: 3,
        kind: "extend-column-header-selection",
      },
    });

    expect(updateGridHeaderSelectionDragModel({
      model: createGridHeaderSelectionDragModel("row"),
      target: { axis: "row", row: 4 },
    })).toEqual({
      axis: "row",
      intent: {
        kind: "extend-row-header-selection",
        row: 4,
      },
    });
  });

  it("clears the update intent when the target is missing or mismatched", () => {
    expect(updateGridHeaderSelectionDragModel({
      model: {
        axis: "column",
        intent: {
          col: 2,
          kind: "extend-column-header-selection",
        },
      },
      target: null,
    })).toEqual({
      axis: "column",
      intent: null,
    });

    expect(updateGridHeaderSelectionDragModel({
      model: createGridHeaderSelectionDragModel("column"),
      target: { axis: "row", row: 4 },
    })).toEqual({
      axis: "column",
      intent: null,
    });
  });

  it("exposes the standard renderer drag lifecycle controller shape", () => {
    const controller = createGridHeaderSelectionDragController({ axis: "column" });
    const model = controller.start();
    const moved = controller.update({
      model,
      target: { axis: "column", col: 5 },
    });

    expect(controller.getPreview(moved)).toBeNull();
    expect(moved.intent).toEqual({
      col: 5,
      kind: "extend-column-header-selection",
    });
    expect(controller.stop({
      commit: false,
      model: moved,
      target: null,
    })).toEqual({
      intent: null,
      model: null,
    });
  });
});
