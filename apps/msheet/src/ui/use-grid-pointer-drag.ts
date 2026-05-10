import {
  useCallback,
  useEffect,
  useRef,
  type PointerEvent as ReactPointerEvent,
  type RefObject,
} from "react";
import type { CellCoord } from "./spreadsheet-ui-session";
import {
  createGridInteractionController,
  type GridCellPointerDragController,
  type GridCellPointerDragModel,
  type GridCellPointerDragStopIntent,
  type GridCellPointerDragUpdateIntent,
} from "./spreadsheet-ui-renderer";
import {
  useGridPointerStoreBridge,
  type GridPointerEditorSelectionRange,
} from "./use-grid-pointer-store-bridge";

const gridInteractionController = createGridInteractionController();

type GetCellFromPoint = (
  clientX: number,
  clientY: number,
  clampToGrid?: boolean,
) => CellCoord | null;

interface UseGridPointerDragOptions {
  gridRef: RefObject<HTMLDivElement | null>;
  getCellFromPoint: GetCellFromPoint;
  onCloseContextMenu: () => void;
}

function restoreEditorFocus(
  target: Element | null,
  selectionRange: GridPointerEditorSelectionRange | null,
) {
  if (!(target instanceof HTMLInputElement || target instanceof HTMLTextAreaElement)) {
    return;
  }

  requestAnimationFrame(() => {
    if (!target.isConnected) return;
    target.focus();

    if (selectionRange && typeof target.setSelectionRange === "function") {
      target.setSelectionRange(selectionRange.start, selectionRange.end);
    }
  });
}

function releasePointerCapture(target: HTMLDivElement, pointerId: number): void {
  if (
    typeof target.hasPointerCapture === "function" &&
    target.hasPointerCapture(pointerId) &&
    typeof target.releasePointerCapture === "function"
  ) {
    target.releasePointerCapture(pointerId);
  }
}

export function useGridPointerDrag({
  gridRef,
  getCellFromPoint,
  onCloseContextMenu,
}: UseGridPointerDragOptions): {
  onPointerDown: (event: ReactPointerEvent<HTMLDivElement>) => void;
} {
  const dragCaptureTarget = useRef<HTMLDivElement | null>(null);
  const dragController = useRef<GridCellPointerDragController | null>(null);
  const dragModel = useRef<GridCellPointerDragModel | null>(null);
  const activePointerId = useRef<number | null>(null);
  const pointerStore = useGridPointerStoreBridge();

  const applyPointerDragUpdateIntent = useCallback((
    intent: GridCellPointerDragUpdateIntent | null,
  ) => {
    if (!intent) return;
    pointerStore.pointerMoveToCell(intent.coord);
  }, [pointerStore]);

  const applyPointerDragStopIntent = useCallback((
    intent: GridCellPointerDragStopIntent | null,
  ) => {
    if (intent?.finalTarget) {
      pointerStore.pointerMoveToCell(intent.finalTarget);
    }
    pointerStore.pointerUp();
  }, [pointerStore]);

  const clearPointerDragState = useCallback(() => {
    dragController.current = null;
    dragModel.current = null;
  }, []);

  const updatePointerDrag = useCallback((clientX: number, clientY: number, clampToGrid: boolean) => {
    const controller = dragController.current;
    const model = dragModel.current;
    if (!controller || !model) return;

    const coord = getCellFromPoint(clientX, clientY, clampToGrid);
    const nextModel = controller.update({
      model,
      target: coord,
    });
    dragModel.current = nextModel;
    applyPointerDragUpdateIntent(nextModel.intent);
  }, [applyPointerDragUpdateIntent, getCellFromPoint]);

  const stopPointerDrag = useCallback((clientX?: number, clientY?: number) => {
    const controller = dragController.current;
    const model = dragModel.current;
    if (!controller || !model) return;

    const coord = clientX !== undefined && clientY !== undefined
      ? getCellFromPoint(clientX, clientY, true)
      : null;
    const result = controller.stop({
      commit: true,
      model,
      target: coord,
    });
    applyPointerDragStopIntent(result.intent);
    clearPointerDragState();
  }, [applyPointerDragStopIntent, clearPointerDragState, getCellFromPoint]);

  const onPointerDown = useCallback(
    (event: ReactPointerEvent<HTMLDivElement>) => {
      if (!event.isPrimary) return;
      if (event.pointerType === "mouse" && event.button !== 0) return;
      onCloseContextMenu();

      const coord = getCellFromPoint(event.clientX, event.clientY);
      if (!coord) return;

      event.preventDefault();
      activePointerId.current = event.pointerId;
      dragCaptureTarget.current = event.currentTarget;
      if (typeof event.currentTarget.setPointerCapture === "function") {
        event.currentTarget.setPointerCapture(event.pointerId);
      }

      const activeEditor = document.activeElement;
      const controller = gridInteractionController.createCellPointerDrag({
        startCell: coord,
      });
      const dragStart = pointerStore.beginPointerDrag(
        coord,
        event.shiftKey,
        event.metaKey || event.ctrlKey,
      );
      dragController.current = controller;
      dragModel.current = controller.start();

      if (dragStart.shouldRestoreEditorFocus) {
        event.stopPropagation();
        restoreEditorFocus(activeEditor, dragStart.editorSelectionRange);
      } else {
        gridRef.current?.focus();
      }

    },
    [getCellFromPoint, gridRef, onCloseContextMenu, pointerStore],
  );

  useEffect(() => {
    const handleWindowPointerMove = (event: PointerEvent) => {
      if (activePointerId.current !== event.pointerId) return;
      updatePointerDrag(event.clientX, event.clientY, true);
    };

    const clearPointerDrag = (event?: PointerEvent) => {
      if (event && activePointerId.current !== event.pointerId) return;

      if (event) {
        stopPointerDrag(event.clientX, event.clientY);
      } else {
        stopPointerDrag();
      }

      const captureTarget = dragCaptureTarget.current;
      if (captureTarget && activePointerId.current !== null) {
        releasePointerCapture(captureTarget, activePointerId.current);
      }

      activePointerId.current = null;
      dragCaptureTarget.current = null;
    };

    const handleWindowPointerUp = (event: PointerEvent) => {
      clearPointerDrag(event);
    };

    const handleWindowPointerCancel = (event: PointerEvent) => {
      clearPointerDrag(event);
    };

    const handleWindowBlur = () => {
      clearPointerDrag();
    };

    document.addEventListener("pointermove", handleWindowPointerMove);
    document.addEventListener("pointerup", handleWindowPointerUp);
    document.addEventListener("pointercancel", handleWindowPointerCancel);
    window.addEventListener("blur", handleWindowBlur);

    return () => {
      document.removeEventListener("pointermove", handleWindowPointerMove);
      document.removeEventListener("pointerup", handleWindowPointerUp);
      document.removeEventListener("pointercancel", handleWindowPointerCancel);
      window.removeEventListener("blur", handleWindowBlur);
    };
  }, [stopPointerDrag, updatePointerDrag]);

  return {
    onPointerDown,
  };
}
