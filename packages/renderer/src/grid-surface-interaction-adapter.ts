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

export interface GridSurfaceCellWindowInteractionHandlers<TWindowPointerEvent> {
  onWindowBlur: () => void;
  onWindowPointerCancel: GridSurfaceEventHandler<TWindowPointerEvent>;
  onWindowPointerMove: GridSurfaceEventHandler<TWindowPointerEvent>;
  onWindowPointerUp: GridSurfaceEventHandler<TWindowPointerEvent>;
}

export interface GridSurfaceTableSelectionInteractionHandlers<TPointerEvent> {
  cursor: string | null;
  onPointerDown: GridSurfacePointerDownHandler<TPointerEvent>;
  onPointerLeave: GridSurfacePointerLeaveHandler;
  onPointerMove: GridSurfacePointerHoverHandler<TPointerEvent>;
}

export interface GridSurfaceInteractionAdapterInput<
  TPointerEvent,
  TMouseEvent,
  TWindowPointerEvent = TPointerEvent,
> {
  body: GridSurfaceBodyInteractionHandlers<TMouseEvent>;
  bodyOverlay: GridSurfaceBodyOverlayInteractionHandlers<TPointerEvent>;
  cell: GridSurfaceCellInteractionHandlers<TPointerEvent>
    & GridSurfaceCellWindowInteractionHandlers<TWindowPointerEvent>;
  tableSelection: GridSurfaceTableSelectionInteractionHandlers<TPointerEvent>;
}

export interface GridSurfaceInteractionAdapter<
  TPointerEvent,
  TMouseEvent,
  TWindowPointerEvent = TPointerEvent,
> {
  onContextMenu: GridSurfaceEventHandler<TMouseEvent>;
  onDoubleClick: GridSurfaceEventHandler<TMouseEvent>;
  onPointerDown: GridSurfaceEventHandler<TPointerEvent>;
  onPointerLeave: GridSurfacePointerLeaveHandler;
  onPointerMove: GridSurfaceEventHandler<TPointerEvent>;
  onWindowBlur: () => void;
  onWindowPointerCancel: GridSurfaceEventHandler<TWindowPointerEvent>;
  onWindowPointerMove: GridSurfaceEventHandler<TWindowPointerEvent>;
  onWindowPointerUp: GridSurfaceEventHandler<TWindowPointerEvent>;
  surfaceCursor: string | null;
}

export function createGridSurfaceInteractionAdapter<
  TPointerEvent,
  TMouseEvent,
  TWindowPointerEvent = TPointerEvent,
>({
  body,
  bodyOverlay,
  cell,
  tableSelection,
}: GridSurfaceInteractionAdapterInput<
  TPointerEvent,
  TMouseEvent,
  TWindowPointerEvent
>): GridSurfaceInteractionAdapter<
  TPointerEvent,
  TMouseEvent,
  TWindowPointerEvent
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
    onWindowBlur: cell.onWindowBlur,
    onWindowPointerCancel: cell.onWindowPointerCancel,
    onWindowPointerMove: cell.onWindowPointerMove,
    onWindowPointerUp: cell.onWindowPointerUp,
    surfaceCursor: resolveGridSurfaceCursor({
      bodyOverlayCursor: bodyOverlay.cursor,
      tableSelectionCursor: tableSelection.cursor,
    }),
  };
}
