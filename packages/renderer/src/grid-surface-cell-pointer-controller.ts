import type { CellCoord } from "@msheet/core/types";
import {
  createGridCellPointerDragController,
  type GridCellPointerDragModel,
  type GridCellPointerDragStopIntent,
} from "./cell-pointer-drag";
import {
  createGridDragLifecycleSession,
  type GridDragLifecycleSession,
} from "./grid-drag-lifecycle";
import type { GridCellPointResolver } from "./grid-surface-interaction-resolver";

export interface GridSurfaceCellPointerCaptureTarget {
  hasPointerCapture?: (pointerId: number) => boolean;
  releasePointerCapture?: (pointerId: number) => void;
  setPointerCapture?: (pointerId: number) => void;
}

export interface GridSurfaceCellPointerEvent {
  button: number;
  clientX: number;
  clientY: number;
  ctrlKey: boolean;
  currentTarget: GridSurfaceCellPointerCaptureTarget;
  isPrimary: boolean;
  metaKey: boolean;
  pointerId: number;
  pointerType: string;
  preventDefault: () => void;
  shiftKey: boolean;
  stopPropagation: () => void;
}

export interface GridSurfaceCellPointerWindowEvent {
  clientX: number;
  clientY: number;
  pointerId: number;
}

export interface GridSurfaceCellPointerDragStart<TEditorSelectionRange> {
  editorSelectionRange: TEditorSelectionRange | null;
  shouldRestoreEditorFocus: boolean;
  shouldFocusGrid?: boolean;
}

export interface GridSurfaceCellPointerActions<TEditorTarget, TEditorSelectionRange> {
  beginPointerDrag: (
    coord: CellCoord,
    shift: boolean,
    additive: boolean,
  ) => GridSurfaceCellPointerDragStart<TEditorSelectionRange>;
  closeContextMenu: () => void;
  focusGrid: () => void;
  getEditorRestoreTarget: () => TEditorTarget;
  pointerMoveToCell: (coord: CellCoord) => void;
  pointerUp: () => void;
  restoreEditorFocus: (
    target: TEditorTarget,
    selectionRange: TEditorSelectionRange | null,
  ) => void;
}

export interface GridSurfaceCellPointerControllerInput<TEditorTarget, TEditorSelectionRange> {
  getActions: () => GridSurfaceCellPointerActions<TEditorTarget, TEditorSelectionRange>;
  getCellFromPoint: () => GridCellPointResolver;
}

export interface GridSurfaceCellPointerController<
  TPointerEvent extends GridSurfaceCellPointerEvent,
  TWindowEvent extends GridSurfaceCellPointerWindowEvent,
> {
  onPointerDown: (event: TPointerEvent) => boolean;
  onWindowBlur: () => void;
  onWindowPointerCancel: (event: TWindowEvent) => void;
  onWindowPointerMove: (event: TWindowEvent) => void;
  onWindowPointerUp: (event: TWindowEvent) => void;
}

type CellPointerDragSession = GridDragLifecycleSession<
  GridCellPointerDragModel,
  CellCoord,
  null,
  GridCellPointerDragStopIntent
>;

export function createGridSurfaceCellPointerController<
  TPointerEvent extends GridSurfaceCellPointerEvent,
  TWindowEvent extends GridSurfaceCellPointerWindowEvent,
  TEditorTarget,
  TEditorSelectionRange,
>({
  getActions,
  getCellFromPoint,
}: GridSurfaceCellPointerControllerInput<TEditorTarget, TEditorSelectionRange>): GridSurfaceCellPointerController<
  TPointerEvent,
  TWindowEvent
> {
  const dragSession: CellPointerDragSession = createGridDragLifecycleSession();
  let activePointerId: number | null = null;
  let dragCaptureTarget: GridSurfaceCellPointerCaptureTarget | null = null;

  const updatePointerDrag = (clientX: number, clientY: number, clampToGrid: boolean) => {
    const coord = getCellFromPoint()(clientX, clientY, clampToGrid);
    const snapshot = dragSession.update(coord);
    const intent = snapshot?.model?.intent ?? null;
    if (intent) {
      getActions().pointerMoveToCell(intent.coord);
    }
  };

  const stopPointerDrag = (clientX?: number, clientY?: number) => {
    const coord = clientX !== undefined && clientY !== undefined
      ? getCellFromPoint()(clientX, clientY, true)
      : null;
    const result = dragSession.stop({
      commit: true,
      target: coord,
    });
    if (!result) return;

    const actions = getActions();
    if (result.intent?.finalTarget) {
      actions.pointerMoveToCell(result.intent.finalTarget);
    }
    actions.pointerUp();
  };

  const clearPointerDrag = (event?: TWindowEvent) => {
    if (event && activePointerId !== event.pointerId) return;

    if (event) {
      stopPointerDrag(event.clientX, event.clientY);
    } else {
      stopPointerDrag();
    }

    if (dragCaptureTarget && activePointerId !== null) {
      releasePointerCapture(dragCaptureTarget, activePointerId);
    }

    activePointerId = null;
    dragCaptureTarget = null;
  };

  return {
    onPointerDown: (event) => {
      if (!event.isPrimary) return false;
      if (event.pointerType === "mouse" && event.button !== 0) return false;

      const actions = getActions();
      actions.closeContextMenu();

      const coord = getCellFromPoint()(event.clientX, event.clientY);
      if (!coord) return false;

      event.preventDefault();
      activePointerId = event.pointerId;
      dragCaptureTarget = event.currentTarget;
      event.currentTarget.setPointerCapture?.(event.pointerId);

      const editorRestoreTarget = actions.getEditorRestoreTarget();
      const dragStart = actions.beginPointerDrag(
        coord,
        event.shiftKey,
        event.metaKey || event.ctrlKey,
      );
      dragSession.start(createGridCellPointerDragController({
        startCell: coord,
      }));

      if (dragStart.shouldRestoreEditorFocus) {
        event.stopPropagation();
        actions.restoreEditorFocus(editorRestoreTarget, dragStart.editorSelectionRange);
      } else if (dragStart.shouldFocusGrid !== false) {
        actions.focusGrid();
      }

      return true;
    },
    onWindowBlur: () => {
      clearPointerDrag();
    },
    onWindowPointerCancel: (event) => {
      clearPointerDrag(event);
    },
    onWindowPointerMove: (event) => {
      if (activePointerId !== event.pointerId) return;
      updatePointerDrag(event.clientX, event.clientY, true);
    },
    onWindowPointerUp: (event) => {
      clearPointerDrag(event);
    },
  };
}

function releasePointerCapture(
  target: GridSurfaceCellPointerCaptureTarget,
  pointerId: number,
): void {
  if (
    typeof target.hasPointerCapture === "function" &&
    target.hasPointerCapture(pointerId) &&
    typeof target.releasePointerCapture === "function"
  ) {
    target.releasePointerCapture(pointerId);
  }
}
