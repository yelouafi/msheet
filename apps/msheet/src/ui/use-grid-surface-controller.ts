import { useMemo, type PointerEvent as ReactPointerEvent } from "react";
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

interface UseGridSurfaceControllerInput {
  bodyOverlayCursor: string | null;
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
  onPointerDown: GridSurfacePointerEventHandler;
  onPointerLeave: GridSurfacePointerLeaveHandler;
  onPointerMove: GridSurfacePointerEventHandler;
  surfaceCursor: string | null;
}

export function useGridSurfaceController({
  bodyOverlayCursor,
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
      onPointerDown,
      onPointerLeave: pointerHover.onPointerLeave,
      onPointerMove: pointerHover.onPointerMove,
      surfaceCursor,
    }),
    [
      onPointerDown,
      pointerHover,
      surfaceCursor,
    ],
  );
}
