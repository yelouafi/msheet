import type { CellCoord } from "@msheet/core/types";
import { describe, expect, it, vi } from "vitest";
import {
  createGridAutofillDragController,
  type GridAutofillDragActions,
  type GridAutofillDragKeyboardEvent,
  type GridAutofillDragPointerEvent,
} from "../grid-autofill-drag-controller";
import type { GridCellPointResolver } from "../grid-surface-interaction-resolver";

interface FillPreview {
  label: string;
}

function cell(row: number, col: number): CellCoord {
  return { row, col };
}

function createActions(
  overrides: Partial<GridAutofillDragActions<FillPreview>> = {},
): GridAutofillDragActions<FillPreview> {
  return {
    canStartAutofillDrag: vi.fn(() => true),
    commitAutofill: vi.fn(),
    focusGrid: vi.fn(),
    resolvePreview: vi.fn((target) => ({
      label: `${target.row}:${target.col}`,
    })),
    setFillPreview: vi.fn(),
    ...overrides,
  };
}

describe("grid autofill drag controller", () => {
  it("starts, previews, and commits autofill drags", () => {
    const actions = createActions();
    const getCellFromPoint = vi.fn<GridCellPointResolver>((
      clientX,
      _clientY,
      clampToGrid = false,
    ) => {
      if (clientX === 20 && clampToGrid) return cell(2, 3);
      if (clientX === 30 && clampToGrid) return cell(4, 5);
      return null;
    });
    const controller = createGridAutofillDragController<
      FillPreview,
      GridAutofillDragPointerEvent,
      GridAutofillDragKeyboardEvent
    >({
      getActions: () => actions,
      getCellFromPoint: () => getCellFromPoint,
    });

    expect(controller.startFillDrag(7)).toBe(true);
    controller.onWindowPointerMove({ clientX: 20, clientY: 10, pointerId: 7 });
    controller.onWindowPointerUp({ clientX: 30, clientY: 10, pointerId: 7 });
    controller.onWindowPointerMove({ clientX: 20, clientY: 10, pointerId: 7 });

    expect(actions.focusGrid).toHaveBeenCalledTimes(1);
    expect(actions.setFillPreview).toHaveBeenCalledTimes(3);
    expect(actions.setFillPreview).toHaveBeenNthCalledWith(1, null);
    expect(actions.setFillPreview).toHaveBeenNthCalledWith(2, { label: "2:3" });
    expect(actions.setFillPreview).toHaveBeenNthCalledWith(3, null);
    expect(actions.commitAutofill).toHaveBeenCalledTimes(1);
    expect(actions.commitAutofill).toHaveBeenCalledWith(cell(4, 5));
  });

  it("does not start when actions reject autofill drag", () => {
    const actions = createActions({
      canStartAutofillDrag: vi.fn(() => false),
    });
    const controller = createGridAutofillDragController<
      FillPreview,
      GridAutofillDragPointerEvent,
      GridAutofillDragKeyboardEvent
    >({
      getActions: () => actions,
      getCellFromPoint: () => () => cell(1, 1),
    });

    expect(controller.startFillDrag(7)).toBe(false);
    controller.onWindowPointerMove({ clientX: 20, clientY: 10, pointerId: 7 });
    controller.onWindowPointerUp({ clientX: 30, clientY: 10, pointerId: 7 });

    expect(actions.focusGrid).not.toHaveBeenCalled();
    expect(actions.setFillPreview).not.toHaveBeenCalled();
    expect(actions.commitAutofill).not.toHaveBeenCalled();
  });

  it("cancels active drags from Escape without committing", () => {
    const actions = createActions();
    const controller = createGridAutofillDragController<
      FillPreview,
      GridAutofillDragPointerEvent,
      GridAutofillDragKeyboardEvent
    >({
      getActions: () => actions,
      getCellFromPoint: () => () => cell(2, 3),
    });

    controller.startFillDrag(7);
    controller.onWindowPointerMove({ clientX: 20, clientY: 10, pointerId: 7 });
    controller.onWindowKeyDown({ key: "Enter" });
    controller.onWindowKeyDown({ key: "Escape" });
    controller.onWindowPointerUp({ clientX: 30, clientY: 10, pointerId: 7 });

    expect(actions.commitAutofill).not.toHaveBeenCalled();
    expect(actions.setFillPreview).toHaveBeenLastCalledWith(null);
  });

  it("cancels active pointer drags without committing", () => {
    const actions = createActions();
    const controller = createGridAutofillDragController<
      FillPreview,
      GridAutofillDragPointerEvent,
      GridAutofillDragKeyboardEvent
    >({
      getActions: () => actions,
      getCellFromPoint: () => () => cell(2, 3),
    });

    controller.startFillDrag(7);
    controller.onWindowPointerMove({ clientX: 20, clientY: 10, pointerId: 7 });
    controller.onWindowPointerCancel({ clientX: 20, clientY: 10, pointerId: 7 });
    controller.onWindowPointerUp({ clientX: 30, clientY: 10, pointerId: 7 });

    expect(actions.commitAutofill).not.toHaveBeenCalled();
    expect(actions.setFillPreview).toHaveBeenLastCalledWith(null);
  });

  it("ignores move, release, and cancel events from other pointers", () => {
    const actions = createActions();
    const controller = createGridAutofillDragController<
      FillPreview,
      GridAutofillDragPointerEvent,
      GridAutofillDragKeyboardEvent
    >({
      getActions: () => actions,
      getCellFromPoint: () => () => cell(2, 3),
    });

    controller.startFillDrag(7);
    controller.onWindowPointerMove({ clientX: 20, clientY: 10, pointerId: 8 });
    controller.onWindowPointerUp({ clientX: 20, clientY: 10, pointerId: 8 });
    controller.onWindowPointerCancel({ clientX: 20, clientY: 10, pointerId: 8 });

    expect(actions.setFillPreview).toHaveBeenCalledTimes(1);
    expect(actions.commitAutofill).not.toHaveBeenCalled();

    controller.onWindowPointerMove({ clientX: 20, clientY: 10, pointerId: 7 });
    controller.onWindowPointerUp({ clientX: 30, clientY: 10, pointerId: 7 });

    expect(actions.setFillPreview).toHaveBeenCalledTimes(3);
    expect(actions.commitAutofill).toHaveBeenCalledWith(cell(2, 3));
  });
});
