import type { CellCoord } from "@msheet/core/types";
import { describe, expect, it, vi } from "vitest";
import {
  createGridSurfaceCellPointerController,
  type GridSurfaceCellPointerActions,
  type GridSurfaceCellPointerCaptureTarget,
  type GridSurfaceCellPointerEvent,
  type GridSurfaceCellPointerWindowEvent,
} from "../grid-surface-cell-pointer-controller";
import type { GridCellPointResolver } from "../grid-surface-interaction-resolver";

interface EditorSelectionRange {
  end: number;
  start: number;
}

interface EditorTarget {
  id: string;
}

function cell(row: number, col: number): CellCoord {
  return { row, col };
}

function createCaptureTarget(): GridSurfaceCellPointerCaptureTarget {
  const capturedPointerIds = new Set<number>();

  return {
    hasPointerCapture: vi.fn((pointerId: number) => capturedPointerIds.has(pointerId)),
    releasePointerCapture: vi.fn((pointerId: number) => {
      capturedPointerIds.delete(pointerId);
    }),
    setPointerCapture: vi.fn((pointerId: number) => {
      capturedPointerIds.add(pointerId);
    }),
  };
}

function createPointerEvent(
  overrides: Partial<GridSurfaceCellPointerEvent> = {},
): GridSurfaceCellPointerEvent {
  return {
    button: 0,
    clientX: 10,
    clientY: 20,
    ctrlKey: false,
    currentTarget: createCaptureTarget(),
    isPrimary: true,
    metaKey: false,
    pointerId: 1,
    pointerType: "mouse",
    preventDefault: vi.fn(),
    shiftKey: false,
    stopPropagation: vi.fn(),
    ...overrides,
  };
}

function createActions(
  overrides: Partial<GridSurfaceCellPointerActions<EditorTarget, EditorSelectionRange>> = {},
): GridSurfaceCellPointerActions<EditorTarget, EditorSelectionRange> {
  return {
    beginPointerDrag: vi.fn(() => ({
      editorSelectionRange: null,
      shouldRestoreEditorFocus: false,
    })),
    closeContextMenu: vi.fn(),
    focusGrid: vi.fn(),
    getEditorRestoreTarget: vi.fn(() => ({ id: "editor" })),
    pointerMoveToCell: vi.fn(),
    pointerUp: vi.fn(),
    restoreEditorFocus: vi.fn(),
    ...overrides,
  };
}

describe("grid surface cell pointer controller", () => {
  it("starts cell drags and commits updates through renderer actions", () => {
    const captureTarget = createCaptureTarget();
    const actions = createActions();
    const getCellFromPoint = vi.fn<GridCellPointResolver>((
      clientX,
      _clientY,
      clampToGrid = false,
    ) => {
      if (clientX === 10) return cell(1, 1);
      if (clientX === 20 && clampToGrid) return cell(2, 3);
      if (clientX === 30 && clampToGrid) return cell(4, 5);
      return null;
    });
    const controller = createGridSurfaceCellPointerController<
      GridSurfaceCellPointerEvent,
      GridSurfaceCellPointerWindowEvent,
      EditorTarget,
      EditorSelectionRange
    >({
      getActions: () => actions,
      getCellFromPoint: () => getCellFromPoint,
    });
    const event = createPointerEvent({
      ctrlKey: true,
      currentTarget: captureTarget,
      pointerId: 7,
      shiftKey: true,
    });

    expect(controller.onPointerDown(event)).toBe(true);
    expect(actions.closeContextMenu).toHaveBeenCalledTimes(1);
    expect(event.preventDefault).toHaveBeenCalledTimes(1);
    expect(captureTarget.setPointerCapture).toHaveBeenCalledWith(7);
    expect(actions.beginPointerDrag).toHaveBeenCalledWith(cell(1, 1), true, true);
    expect(actions.focusGrid).toHaveBeenCalledTimes(1);

    controller.onWindowPointerMove({ clientX: 20, clientY: 20, pointerId: 999 });
    controller.onWindowPointerMove({ clientX: 20, clientY: 20, pointerId: 7 });
    controller.onWindowPointerUp({ clientX: 30, clientY: 20, pointerId: 7 });
    controller.onWindowPointerMove({ clientX: 20, clientY: 20, pointerId: 7 });

    expect(actions.pointerMoveToCell).toHaveBeenCalledTimes(2);
    expect(actions.pointerMoveToCell).toHaveBeenNthCalledWith(1, cell(2, 3));
    expect(actions.pointerMoveToCell).toHaveBeenNthCalledWith(2, cell(4, 5));
    expect(actions.pointerUp).toHaveBeenCalledTimes(1);
    expect(captureTarget.releasePointerCapture).toHaveBeenCalledWith(7);
  });

  it("restores formula editor focus when the pointer drag starts formula refs", () => {
    const editorTarget = { id: "formula-editor" };
    const editorSelectionRange = { end: 6, start: 2 };
    const actions = createActions({
      beginPointerDrag: vi.fn(() => ({
        editorSelectionRange,
        shouldRestoreEditorFocus: true,
      })),
      getEditorRestoreTarget: vi.fn(() => editorTarget),
    });
    const controller = createGridSurfaceCellPointerController<
      GridSurfaceCellPointerEvent,
      GridSurfaceCellPointerWindowEvent,
      EditorTarget,
      EditorSelectionRange
    >({
      getActions: () => actions,
      getCellFromPoint: () => () => cell(1, 1),
    });
    const event = createPointerEvent();

    expect(controller.onPointerDown(event)).toBe(true);

    expect(event.stopPropagation).toHaveBeenCalledTimes(1);
    expect(actions.restoreEditorFocus).toHaveBeenCalledWith(editorTarget, editorSelectionRange);
    expect(actions.focusGrid).not.toHaveBeenCalled();
  });

  it("ignores non-primary, secondary mouse, and empty cell pointer starts", () => {
    const actions = createActions();
    const controller = createGridSurfaceCellPointerController<
      GridSurfaceCellPointerEvent,
      GridSurfaceCellPointerWindowEvent,
      EditorTarget,
      EditorSelectionRange
    >({
      getActions: () => actions,
      getCellFromPoint: () => () => null,
    });

    expect(controller.onPointerDown(createPointerEvent({ isPrimary: false }))).toBe(false);
    expect(controller.onPointerDown(createPointerEvent({ button: 2 }))).toBe(false);
    expect(controller.onPointerDown(createPointerEvent())).toBe(false);

    expect(actions.beginPointerDrag).not.toHaveBeenCalled();
  });

  it("finishes an active drag on window blur without a final target", () => {
    const captureTarget = createCaptureTarget();
    const actions = createActions();
    const controller = createGridSurfaceCellPointerController<
      GridSurfaceCellPointerEvent,
      GridSurfaceCellPointerWindowEvent,
      EditorTarget,
      EditorSelectionRange
    >({
      getActions: () => actions,
      getCellFromPoint: () => () => cell(1, 1),
    });

    controller.onPointerDown(createPointerEvent({
      currentTarget: captureTarget,
      pointerId: 3,
    }));
    controller.onWindowBlur();

    expect(actions.pointerMoveToCell).not.toHaveBeenCalled();
    expect(actions.pointerUp).toHaveBeenCalledTimes(1);
    expect(captureTarget.releasePointerCapture).toHaveBeenCalledWith(3);
  });
});
