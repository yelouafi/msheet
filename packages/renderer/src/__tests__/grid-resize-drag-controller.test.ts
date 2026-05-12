import { describe, expect, it, vi } from "vitest";
import {
  createGridResizeDragController,
  type GridResizeDragActions,
  type GridResizeDragKeyboardEvent,
  type GridResizeDragMouseEvent,
} from "../grid-resize-drag-controller";

function createActions(
  overrides: Partial<GridResizeDragActions> = {},
): GridResizeDragActions {
  return {
    commitResize: vi.fn(),
    getResizeTargetIndexes: vi.fn(() => [1, 3]),
    setResizePreview: vi.fn(),
    ...overrides,
  };
}

describe("grid resize drag controller", () => {
  it("starts, previews, and commits resize drags", () => {
    const actions = createActions();
    const controller = createGridResizeDragController<
      GridResizeDragMouseEvent,
      GridResizeDragKeyboardEvent
    >({
      getActions: () => actions,
    });
    const event = {
      clientX: 140,
      clientY: 5,
      preventDefault: vi.fn(),
    };

    controller.startResizeDrag("column", 1, 100, 80);
    controller.onWindowMouseMove(event);
    controller.onWindowMouseUp();

    expect(actions.getResizeTargetIndexes).toHaveBeenCalledWith("column", 1);
    expect(actions.setResizePreview).toHaveBeenNthCalledWith(1, {
      axis: "column",
      currentClientPos: 100,
      size: 80,
    });
    expect(event.preventDefault).toHaveBeenCalledTimes(1);
    expect(actions.setResizePreview).toHaveBeenNthCalledWith(2, {
      axis: "column",
      currentClientPos: 140,
      size: 120,
    });
    expect(actions.commitResize).toHaveBeenCalledWith({
      axis: "column",
      size: 120,
      targetIndexes: [1, 3],
    });
    expect(actions.setResizePreview).toHaveBeenLastCalledWith(null);
  });

  it("cancels active resize drags from Escape and blur", () => {
    const actions = createActions();
    const controller = createGridResizeDragController<
      GridResizeDragMouseEvent,
      GridResizeDragKeyboardEvent
    >({
      getActions: () => actions,
    });
    const escapeEvent = {
      key: "Escape",
      preventDefault: vi.fn(),
    };

    controller.startResizeDrag("row", 4, 100, 24);
    controller.onWindowKeyDown({ key: "Enter" });
    controller.onWindowKeyDown(escapeEvent);
    controller.onWindowMouseUp();
    controller.startResizeDrag("row", 4, 100, 24);
    controller.onWindowBlur();

    expect(escapeEvent.preventDefault).toHaveBeenCalledTimes(1);
    expect(actions.commitResize).not.toHaveBeenCalled();
    expect(actions.setResizePreview).toHaveBeenLastCalledWith(null);
  });
});
