import {
  useMemo,
  type MouseEvent as ReactMouseEvent,
  type PointerEvent as ReactPointerEvent,
  type RefObject,
} from "react";
import type { GridContextMenuState } from "./grid-context-menu-types";
import { resolveGridSurfaceCursor } from "./grid-surface-cursor";
import {
  createGridSurfacePointerDownDispatcher,
  type GridSurfacePointerDownHandler,
} from "./grid-surface-pointer-dispatcher";
import {
  createGridSurfacePointerHoverDispatcher,
  type GridSurfacePointerHoverHandler,
  type GridSurfacePointerLeaveHandler,
} from "./grid-surface-pointer-hover-dispatcher";
import type { CellCoord, SelectionState } from "./spreadsheet-ui-session";
import { useGridBodyInteractions } from "./use-grid-body-interactions";

type GridSurfacePointerEvent = ReactPointerEvent<HTMLDivElement>;
type GridSurfacePointerEventHandler = (event: GridSurfacePointerEvent) => void;
type GridSurfaceMouseEvent = ReactMouseEvent<HTMLDivElement>;
type GridSurfaceMouseEventHandler = (event: GridSurfaceMouseEvent) => void;
type GridSurfaceMouseEventPredicate = (event: GridSurfaceMouseEvent) => boolean;
type GetCellFromPoint = (
  clientX: number,
  clientY: number,
  clampToGrid?: boolean,
) => CellCoord | null;

interface UseGridSurfaceControllerInput {
  bodyOverlayCursor: string | null;
  cols: number;
  getCellFromPoint: GetCellFromPoint;
  gridRef: RefObject<HTMLDivElement | null>;
  onBodyOverlayPointerDown: GridSurfacePointerDownHandler<GridSurfacePointerEvent>;
  onBodyOverlayPointerLeave: GridSurfacePointerLeaveHandler;
  onBodyOverlayPointerMove: GridSurfacePointerHoverHandler<GridSurfacePointerEvent>;
  onCellPointerDown: GridSurfacePointerDownHandler<GridSurfacePointerEvent>;
  onCloseContextMenu: () => void;
  onOpenContextMenu: (state: GridContextMenuState) => void;
  onTableSelectionPointerDown: GridSurfacePointerDownHandler<GridSurfacePointerEvent>;
  onTableSelectionPointerLeave: GridSurfacePointerLeaveHandler;
  onTableSelectionPointerMove: GridSurfacePointerHoverHandler<GridSurfacePointerEvent>;
  rows: number;
  selection: SelectionState;
  shouldSuppressDoubleClick?: GridSurfaceMouseEventPredicate;
  tableSelectionCursor: string | null;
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
  bodyOverlayCursor,
  cols,
  getCellFromPoint,
  gridRef,
  onBodyOverlayPointerDown,
  onBodyOverlayPointerLeave,
  onBodyOverlayPointerMove,
  onCellPointerDown,
  onCloseContextMenu,
  onOpenContextMenu,
  onTableSelectionPointerDown,
  onTableSelectionPointerLeave,
  onTableSelectionPointerMove,
  rows,
  selection,
  shouldSuppressDoubleClick,
  tableSelectionCursor,
}: UseGridSurfaceControllerInput): GridSurfaceController {
  const {
    onDoubleClick,
    onContextMenu,
  } = useGridBodyInteractions({
    gridRef,
    rows,
    cols,
    getCellFromPoint,
    selection,
    shouldSuppressDoubleClick,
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
