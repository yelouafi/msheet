import {
  useMemo,
  type MouseEvent as ReactMouseEvent,
  type PointerEvent as ReactPointerEvent,
} from "react";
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

type GridSurfacePointerEvent = ReactPointerEvent<HTMLDivElement>;
type GridSurfacePointerEventHandler = (event: GridSurfacePointerEvent) => void;
type GridSurfaceMouseEvent = ReactMouseEvent<HTMLDivElement>;
type GridSurfaceMouseEventHandler = (event: GridSurfaceMouseEvent) => void;

interface UseGridSurfaceControllerInput {
  bodyOverlayCursor: string | null;
  onContextMenu: GridSurfaceMouseEventHandler;
  onDoubleClick: GridSurfaceMouseEventHandler;
  onBodyOverlayPointerDown: GridSurfacePointerDownHandler<GridSurfacePointerEvent>;
  onBodyOverlayPointerLeave: GridSurfacePointerLeaveHandler;
  onBodyOverlayPointerMove: GridSurfacePointerHoverHandler<GridSurfacePointerEvent>;
  onCellPointerDown: GridSurfacePointerDownHandler<GridSurfacePointerEvent>;
  onTableSelectionPointerDown: GridSurfacePointerDownHandler<GridSurfacePointerEvent>;
  onTableSelectionPointerLeave: GridSurfacePointerLeaveHandler;
  onTableSelectionPointerMove: GridSurfacePointerHoverHandler<GridSurfacePointerEvent>;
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
  onContextMenu,
  onDoubleClick,
  onBodyOverlayPointerDown,
  onBodyOverlayPointerLeave,
  onBodyOverlayPointerMove,
  onCellPointerDown,
  onTableSelectionPointerDown,
  onTableSelectionPointerLeave,
  onTableSelectionPointerMove,
  tableSelectionCursor,
}: UseGridSurfaceControllerInput): GridSurfaceController {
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
