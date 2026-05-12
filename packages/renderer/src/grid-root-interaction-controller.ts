type GridRootEventHandler<TEvent> = (event: TEvent) => void;

export interface GridRootHeaderController<TMouseEvent, TWindowMouseEvent> {
  onContextMenu: GridRootEventHandler<TMouseEvent>;
  onDoubleClick: GridRootEventHandler<TMouseEvent>;
  onMouseDown: GridRootEventHandler<TMouseEvent>;
  onMouseLeave: () => void;
  onMouseMove: GridRootEventHandler<TMouseEvent>;
  onWindowBlur: () => void;
  onWindowMouseMove: GridRootEventHandler<TWindowMouseEvent>;
  onWindowMouseUp: () => void;
}

export interface GridRootWindowDragController<
  TWindowMouseEvent,
  TKeyboardEvent,
> {
  onWindowBlur?: () => void;
  onWindowKeyDown?: GridRootEventHandler<TKeyboardEvent>;
  onWindowMouseMove?: GridRootEventHandler<TWindowMouseEvent>;
  onWindowMouseUp?: GridRootEventHandler<TWindowMouseEvent>;
}

export interface GridRootInteractionControllerInput<
  TMouseEvent,
  TWindowMouseEvent,
  TKeyboardEvent,
> {
  getHeaderController: () =>
    | GridRootHeaderController<TMouseEvent, TWindowMouseEvent>
    | null;
  getWindowDragControllers: () => readonly GridRootWindowDragController<
    TWindowMouseEvent,
    TKeyboardEvent
  >[];
}

export interface GridRootInteractionController<
  TMouseEvent,
  TWindowMouseEvent,
  TKeyboardEvent,
> {
  onContextMenu: GridRootEventHandler<TMouseEvent>;
  onDoubleClick: GridRootEventHandler<TMouseEvent>;
  onMouseDown: GridRootEventHandler<TMouseEvent>;
  onMouseLeave: GridRootEventHandler<TMouseEvent>;
  onMouseMove: GridRootEventHandler<TMouseEvent>;
  onWindowBlur: () => void;
  onWindowKeyDown: GridRootEventHandler<TKeyboardEvent>;
  onWindowMouseMove: GridRootEventHandler<TWindowMouseEvent>;
  onWindowMouseUp: GridRootEventHandler<TWindowMouseEvent>;
}

export function createGridRootInteractionController<
  TMouseEvent,
  TWindowMouseEvent,
  TKeyboardEvent,
>({
  getHeaderController,
  getWindowDragControllers,
}: GridRootInteractionControllerInput<
  TMouseEvent,
  TWindowMouseEvent,
  TKeyboardEvent
>): GridRootInteractionController<TMouseEvent, TWindowMouseEvent, TKeyboardEvent> {
  return {
    onContextMenu: (event) => {
      getHeaderController()?.onContextMenu(event);
    },
    onDoubleClick: (event) => {
      getHeaderController()?.onDoubleClick(event);
    },
    onMouseDown: (event) => {
      getHeaderController()?.onMouseDown(event);
    },
    onMouseLeave: () => {
      getHeaderController()?.onMouseLeave();
    },
    onMouseMove: (event) => {
      getHeaderController()?.onMouseMove(event);
    },
    onWindowBlur: () => {
      getHeaderController()?.onWindowBlur();
      for (const controller of getWindowDragControllers()) {
        controller.onWindowBlur?.();
      }
    },
    onWindowKeyDown: (event) => {
      for (const controller of getWindowDragControllers()) {
        controller.onWindowKeyDown?.(event);
      }
    },
    onWindowMouseMove: (event) => {
      getHeaderController()?.onWindowMouseMove(event);
      for (const controller of getWindowDragControllers()) {
        controller.onWindowMouseMove?.(event);
      }
    },
    onWindowMouseUp: (event) => {
      getHeaderController()?.onWindowMouseUp();
      for (const controller of getWindowDragControllers()) {
        controller.onWindowMouseUp?.(event);
      }
    },
  };
}
