import {
  useMemo,
  type MouseEvent as ReactMouseEvent,
  type PointerEvent as ReactPointerEvent,
  type RefObject,
} from "react";
import type { GridContextMenuState } from "./grid-context-menu-types";
import { resolveGridSurfaceCursor } from "./grid-surface-cursor";
import { createGridSurfacePointerDownDispatcher } from "./grid-surface-pointer-dispatcher";
import {
  createGridSurfacePointerHoverDispatcher,
  type GridSurfacePointerLeaveHandler,
} from "./grid-surface-pointer-hover-dispatcher";
import type { GridSurfaceInteractionInput } from "./grid-surface-interaction-input";
import { useGridBodyInteractions } from "./use-grid-body-interactions";
import { useGridBodyOverlayInteractions } from "./use-grid-body-overlay-interactions";
import { useGridPointerDrag } from "./use-grid-pointer-drag";
import { useGridTableSelection } from "./use-grid-table-selection";

type GridSurfacePointerEvent = ReactPointerEvent<HTMLDivElement>;
type GridSurfacePointerEventHandler = (event: GridSurfacePointerEvent) => void;
type GridSurfaceMouseEvent = ReactMouseEvent<HTMLDivElement>;
type GridSurfaceMouseEventHandler = (event: GridSurfaceMouseEvent) => void;

interface UseGridSurfaceControllerInput {
  gridRef: RefObject<HTMLDivElement | null>;
  interaction: GridSurfaceInteractionInput;
  onCloseContextMenu: () => void;
  onOpenContextMenu: (state: GridContextMenuState) => void;
}

export interface GridSurfaceController {
  onContextMenu: GridSurfaceMouseEventHandler;
  onDoubleClick: GridSurfaceMouseEventHandler;
  onPointerDown: GridSurfacePointerEventHandler;
  onPointerLeave: GridSurfacePointerLeaveHandler;
  onPointerMove: GridSurfacePointerEventHandler;
  surfaceCursor: string | null;
}

export function useGridSurfaceController({
  gridRef,
  interaction,
  onCloseContextMenu,
  onOpenContextMenu,
}: UseGridSurfaceControllerInput): GridSurfaceController {
  const {
    cols,
    getCellFromPoint,
    interactionResolver,
    rows,
    selection,
    startFillDrag,
    startTableResizeDrag,
  } = interaction;
  const {
    bodyOverlayCursor,
    onBodyOverlayPointerDown,
    onBodyOverlayPointerLeave,
    onBodyOverlayPointerMove,
  } = useGridBodyOverlayInteractions({
    interactionResolver,
    startFillDrag,
    startTableResizeDrag,
  });
  const {
    tableSelectionCursor,
    isTableSelectionEvent,
    onTableSelectionPointerDown,
    onTableSelectionPointerLeave,
    onTableSelectionPointerMove,
  } = useGridTableSelection({
    interactionResolver,
    selection,
  });
  const {
    onPointerDown: onCellPointerDown,
  } = useGridPointerDrag({
    gridRef,
    getCellFromPoint,
    onCloseContextMenu,
  });
  const {
    onDoubleClick,
    onContextMenu,
  } = useGridBodyInteractions({
    gridRef,
    rows,
    cols,
    getCellFromPoint,
    selection,
    shouldSuppressDoubleClick: isTableSelectionEvent,
    onCloseContextMenu,
    onOpenContextMenu,
  });
  const surfaceCursor = resolveGridSurfaceCursor({
    bodyOverlayCursor,
    tableSelectionCursor,
  });
  const onPointerDown = useMemo(
    () => createGridSurfacePointerDownDispatcher({
      onBodyOverlayPointerDown,
      onCellPointerDown,
      onTableSelectionPointerDown,
    }),
    [
      onBodyOverlayPointerDown,
      onCellPointerDown,
      onTableSelectionPointerDown,
    ],
  );
  const pointerHover = useMemo(
    () => createGridSurfacePointerHoverDispatcher({
      onBodyOverlayPointerLeave,
      onBodyOverlayPointerMove,
      onTableSelectionPointerLeave,
      onTableSelectionPointerMove,
    }),
    [
      onBodyOverlayPointerLeave,
      onBodyOverlayPointerMove,
      onTableSelectionPointerLeave,
      onTableSelectionPointerMove,
    ],
  );

  return useMemo(
    () => ({
      onContextMenu,
      onDoubleClick,
      onPointerDown,
      onPointerLeave: pointerHover.onPointerLeave,
      onPointerMove: pointerHover.onPointerMove,
      surfaceCursor,
    }),
    [
      onContextMenu,
      onDoubleClick,
      onPointerDown,
      pointerHover,
      surfaceCursor,
    ],
  );
}
