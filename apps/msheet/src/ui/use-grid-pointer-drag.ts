import {
  useMemo,
  useRef,
  type RefObject,
} from "react";
import type { CellCoord } from "./spreadsheet-ui-session";
import type {
  GridRootSurfacePointerEvent,
} from "./grid-root-interaction-types";
import {
  createGridSurfaceCellPointerController,
  type GridSurfaceCellPointerActions,
  type GridSurfaceCellPointerController,
} from "./spreadsheet-ui-renderer";
import {
  useGridPointerStoreBridge,
  type GridPointerEditorSelectionRange,
} from "./use-grid-pointer-store-bridge";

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

interface GridPointerDragControllerContext {
  getCellFromPoint: GetCellFromPoint;
  gridRef: RefObject<HTMLDivElement | null>;
  onCloseContextMenu: () => void;
  pointerStore: ReturnType<typeof useGridPointerStoreBridge>;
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

export function useGridPointerDrag({
  gridRef,
  getCellFromPoint,
  onCloseContextMenu,
}: UseGridPointerDragOptions): GridSurfaceCellPointerController<
  GridRootSurfacePointerEvent,
  PointerEvent
> {
  const pointerStore = useGridPointerStoreBridge();
  const controllerContextRef = useRef<GridPointerDragControllerContext>({
    getCellFromPoint,
    gridRef,
    onCloseContextMenu,
    pointerStore,
  });
  controllerContextRef.current = {
    getCellFromPoint,
    gridRef,
    onCloseContextMenu,
    pointerStore,
  };
  const pointerController = useMemo<GridSurfaceCellPointerController<
    GridRootSurfacePointerEvent,
    PointerEvent
  >>(
    () => createGridSurfaceCellPointerController({
      getActions: () => createGridPointerDragActions(controllerContextRef.current),
      getCellFromPoint: () => controllerContextRef.current.getCellFromPoint,
    }),
    [],
  );

  return pointerController;
}

function createGridPointerDragActions({
  gridRef,
  onCloseContextMenu,
  pointerStore,
}: GridPointerDragControllerContext): GridSurfaceCellPointerActions<
  Element | null,
  GridPointerEditorSelectionRange
> {
  return {
    beginPointerDrag: pointerStore.beginPointerDrag,
    closeContextMenu: onCloseContextMenu,
    focusGrid: () => {
      gridRef.current?.focus();
    },
    getEditorRestoreTarget: () => document.activeElement,
    pointerMoveToCell: pointerStore.pointerMoveToCell,
    pointerUp: pointerStore.pointerUp,
    restoreEditorFocus,
  };
}
