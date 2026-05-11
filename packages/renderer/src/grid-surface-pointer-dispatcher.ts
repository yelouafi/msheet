export type GridSurfacePointerDownHandler<TEvent> = (event: TEvent) => boolean | void;

export interface GridSurfacePointerDownDispatcherInput<TEvent> {
  onBodyOverlayPointerDown: GridSurfacePointerDownHandler<TEvent>;
  onCellPointerDown: GridSurfacePointerDownHandler<TEvent>;
  onTableSelectionPointerDown: GridSurfacePointerDownHandler<TEvent>;
}

export function createGridSurfacePointerDownDispatcher<TEvent>({
  onBodyOverlayPointerDown,
  onCellPointerDown,
  onTableSelectionPointerDown,
}: GridSurfacePointerDownDispatcherInput<TEvent>): (event: TEvent) => void {
  return (event) => {
    if (onBodyOverlayPointerDown(event)) return;
    if (onTableSelectionPointerDown(event)) return;
    onCellPointerDown(event);
  };
}
