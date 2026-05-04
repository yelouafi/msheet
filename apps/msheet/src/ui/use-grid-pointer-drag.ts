import {
  useCallback,
  useEffect,
  useRef,
  type PointerEvent as ReactPointerEvent,
  type RefObject,
} from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import type { CellCoord } from "./spreadsheet-ui-session";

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

function restoreEditorFocus(target: Element | null) {
  if (!(target instanceof HTMLInputElement || target instanceof HTMLTextAreaElement)) {
    return;
  }

  requestAnimationFrame(() => {
    if (!target.isConnected) return;
    target.focus();

    if (typeof target.setSelectionRange === "function") {
      const { editorSelectionStart, editorSelectionEnd } = useSpreadsheetStore.getState();
      target.setSelectionRange(editorSelectionStart, editorSelectionEnd);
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
  const isDragging = useRef(false);
  const activePointerId = useRef<number | null>(null);

  const updatePointerDrag = useCallback((clientX: number, clientY: number, clampToGrid: boolean) => {
    if (!isDragging.current) return;

    const coord = getCellFromPoint(clientX, clientY, clampToGrid);
    if (!coord) return;

    useSpreadsheetStore.getState().pointerMoveToCell(coord);
  }, [getCellFromPoint]);

  const stopPointerDrag = useCallback((clientX?: number, clientY?: number) => {
    if (!isDragging.current) return;

    if (clientX !== undefined && clientY !== undefined) {
      updatePointerDrag(clientX, clientY, true);
    }

    useSpreadsheetStore.getState().pointerUp();
    isDragging.current = false;
  }, [updatePointerDrag]);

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

      const state = useSpreadsheetStore.getState();
      const activeEditor = state.isFormulaMode() ? document.activeElement : null;
      state.pointerDownOnCell(coord, event.shiftKey, event.metaKey || event.ctrlKey);

      const nextState = useSpreadsheetStore.getState();
      if (nextState.pointerMode === "formulaRef") {
        event.stopPropagation();
        restoreEditorFocus(activeEditor);
      } else {
        gridRef.current?.focus();
      }

      isDragging.current = true;
    },
    [getCellFromPoint, gridRef, onCloseContextMenu],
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
