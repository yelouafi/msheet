export type GridSurfacePointerHoverHandler<TEvent> = (event: TEvent) => void;
export type GridSurfacePointerLeaveHandler = () => void;

export interface GridSurfacePointerHoverDispatcher<TEvent> {
  onPointerLeave: GridSurfacePointerLeaveHandler;
  onPointerMove: GridSurfacePointerHoverHandler<TEvent>;
}

export interface GridSurfacePointerHoverDispatcherInput<TEvent> {
  onBodyOverlayPointerLeave: GridSurfacePointerLeaveHandler;
  onBodyOverlayPointerMove: GridSurfacePointerHoverHandler<TEvent>;
  onTableSelectionPointerLeave: GridSurfacePointerLeaveHandler;
  onTableSelectionPointerMove: GridSurfacePointerHoverHandler<TEvent>;
}

export function createGridSurfacePointerHoverDispatcher<TEvent>({
  onBodyOverlayPointerLeave,
  onBodyOverlayPointerMove,
  onTableSelectionPointerLeave,
  onTableSelectionPointerMove,
}: GridSurfacePointerHoverDispatcherInput<TEvent>): GridSurfacePointerHoverDispatcher<TEvent> {
  return {
    onPointerLeave: () => {
      onBodyOverlayPointerLeave();
      onTableSelectionPointerLeave();
    },
    onPointerMove: (event) => {
      onBodyOverlayPointerMove(event);
      onTableSelectionPointerMove(event);
    },
  };
}
