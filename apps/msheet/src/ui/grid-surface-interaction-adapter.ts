import type { GridSurfaceInteractionInput } from "./grid-surface-interaction-input";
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

type GridSurfaceEventHandler<TEvent> = (event: TEvent) => void;

export interface GridSurfaceBodyInteractionHandlers<TMouseEvent> {
  onContextMenu: GridSurfaceEventHandler<TMouseEvent>;
  onDoubleClick: GridSurfaceEventHandler<TMouseEvent>;
}

export interface GridSurfaceBodyOverlayInteractionHandlers<TPointerEvent> {
  cursor: string | null;
  onPointerDown: GridSurfacePointerDownHandler<TPointerEvent>;
  onPointerLeave: GridSurfacePointerLeaveHandler;
  onPointerMove: GridSurfacePointerHoverHandler<TPointerEvent>;
}

export interface GridSurfaceCellInteractionHandlers<TPointerEvent> {
  onPointerDown: GridSurfacePointerDownHandler<TPointerEvent>;
}

export interface GridSurfaceTableSelectionInteractionHandlers<TPointerEvent> {
  cursor: string | null;
  onPointerDown: GridSurfacePointerDownHandler<TPointerEvent>;
  onPointerLeave: GridSurfacePointerLeaveHandler;
  onPointerMove: GridSurfacePointerHoverHandler<TPointerEvent>;
}

export interface GridSurfaceInteractionAdapterInput<TPointerEvent, TMouseEvent> {
  body: GridSurfaceBodyInteractionHandlers<TMouseEvent>;
  bodyOverlay: GridSurfaceBodyOverlayInteractionHandlers<TPointerEvent>;
  cell: GridSurfaceCellInteractionHandlers<TPointerEvent>;
  interaction: GridSurfaceInteractionInput;
  tableSelection: GridSurfaceTableSelectionInteractionHandlers<TPointerEvent>;
}

export interface GridSurfaceInteractionAdapter<TPointerEvent, TMouseEvent> {
  onContextMenu: GridSurfaceEventHandler<TMouseEvent>;
  onDoubleClick: GridSurfaceEventHandler<TMouseEvent>;
  onPointerDown: GridSurfaceEventHandler<TPointerEvent>;
  onPointerLeave: GridSurfacePointerLeaveHandler;
  onPointerMove: GridSurfaceEventHandler<TPointerEvent>;
  surfaceCursor: string | null;
}

export function createGridSurfaceInteractionAdapter<TPointerEvent, TMouseEvent>({
  body,
  bodyOverlay,
  cell,
  tableSelection,
}: GridSurfaceInteractionAdapterInput<TPointerEvent, TMouseEvent>): GridSurfaceInteractionAdapter<
  TPointerEvent,
  TMouseEvent
> {
  const pointerHover = createGridSurfacePointerHoverDispatcher({
    onBodyOverlayPointerLeave: bodyOverlay.onPointerLeave,
    onBodyOverlayPointerMove: bodyOverlay.onPointerMove,
    onTableSelectionPointerLeave: tableSelection.onPointerLeave,
    onTableSelectionPointerMove: tableSelection.onPointerMove,
  });

  return {
    onContextMenu: body.onContextMenu,
    onDoubleClick: body.onDoubleClick,
    onPointerDown: createGridSurfacePointerDownDispatcher({
      onBodyOverlayPointerDown: bodyOverlay.onPointerDown,
      onCellPointerDown: cell.onPointerDown,
      onTableSelectionPointerDown: tableSelection.onPointerDown,
    }),
    onPointerLeave: pointerHover.onPointerLeave,
    onPointerMove: pointerHover.onPointerMove,
    surfaceCursor: resolveGridSurfaceCursor({
      bodyOverlayCursor: bodyOverlay.cursor,
      tableSelectionCursor: tableSelection.cursor,
    }),
  };
}
