import { describe, expect, it } from "vitest";
import {
  createGridCellPointerDragController,
  createGridCellPointerDragModel,
  updateGridCellPointerDragModel,
} from "../cell-pointer-drag";

describe("cell pointer drag", () => {
  it("creates move intents from resolved cell targets", () => {
    expect(updateGridCellPointerDragModel({
      model: createGridCellPointerDragModel({ row: 1, col: 1 }),
      target: { row: 3, col: 2 },
    })).toEqual({
      intent: {
        coord: { row: 3, col: 2 },
        kind: "move-cell-pointer-drag",
      },
      startCell: { row: 1, col: 1 },
      target: { row: 3, col: 2 },
    });
  });

  it("clears the update intent when no target resolves", () => {
    expect(updateGridCellPointerDragModel({
      model: {
        intent: {
          coord: { row: 3, col: 2 },
          kind: "move-cell-pointer-drag",
        },
        startCell: { row: 1, col: 1 },
        target: { row: 3, col: 2 },
      },
      target: null,
    })).toEqual({
      intent: null,
      startCell: { row: 1, col: 1 },
      target: { row: 3, col: 2 },
    });
  });

  it("exposes the standard renderer drag lifecycle controller shape", () => {
    const controller = createGridCellPointerDragController({
      startCell: { row: 1, col: 1 },
    });
    const model = controller.start();
    const moved = controller.update({
      model,
      target: { row: 4, col: 3 },
    });

    expect(controller.getPreview(moved)).toBeNull();
    expect(moved.intent).toEqual({
      coord: { row: 4, col: 3 },
      kind: "move-cell-pointer-drag",
    });
    expect(controller.stop({
      commit: true,
      model: moved,
      target: { row: 5, col: 4 },
    })).toEqual({
      intent: {
        finalTarget: { row: 5, col: 4 },
        kind: "finish-cell-pointer-drag",
      },
      model: null,
    });
    expect(controller.stop({
      commit: false,
      model: moved,
      target: null,
    })).toEqual({
      intent: {
        finalTarget: null,
        kind: "finish-cell-pointer-drag",
      },
      model: null,
    });
  });
});
