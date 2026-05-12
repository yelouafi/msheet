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

export interface GridRootSurfaceController<
  TPointerEvent,
  TMouseEvent,
  TWindowPointerEvent,
> {
  onContextMenu: GridRootEventHandler<TMouseEvent>;
  onDoubleClick: GridRootEventHandler<TMouseEvent>;
  onPointerDown: GridRootEventHandler<TPointerEvent>;
  onPointerLeave: () => void;
  onPointerMove: GridRootEventHandler<TPointerEvent>;
  onWindowBlur: () => void;
  onWindowPointerCancel: GridRootEventHandler<TWindowPointerEvent>;
  onWindowPointerMove: GridRootEventHandler<TWindowPointerEvent>;
  onWindowPointerUp: GridRootEventHandler<TWindowPointerEvent>;
  surfaceCursor: string | null;
}

export interface GridRootSurfaceInteractionController<
  TPointerEvent,
  TMouseEvent,
  TWindowPointerEvent,
> {
  onContextMenu: GridRootEventHandler<TMouseEvent>;
  onDoubleClick: GridRootEventHandler<TMouseEvent>;
  onPointerDown: GridRootEventHandler<TPointerEvent>;
  onPointerLeave: GridRootEventHandler<TPointerEvent>;
  onPointerMove: GridRootEventHandler<TPointerEvent>;
  onWindowPointerCancel: GridRootEventHandler<TWindowPointerEvent>;
  onWindowPointerMove: GridRootEventHandler<TWindowPointerEvent>;
  onWindowPointerUp: GridRootEventHandler<TWindowPointerEvent>;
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
  TPointerEvent = TMouseEvent,
  TSurfaceMouseEvent = TMouseEvent,
  TWindowPointerEvent = TPointerEvent,
> {
  getHeaderController: () =>
    | GridRootHeaderController<TMouseEvent, TWindowMouseEvent>
    | null;
  getSurfaceController?: () =>
    | GridRootSurfaceController<
      TPointerEvent,
      TSurfaceMouseEvent,
      TWindowPointerEvent
    >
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
  TPointerEvent = TMouseEvent,
  TSurfaceMouseEvent = TMouseEvent,
  TWindowPointerEvent = TPointerEvent,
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
  surface: GridRootSurfaceInteractionController<
    TPointerEvent,
    TSurfaceMouseEvent,
    TWindowPointerEvent
  >;
}

export function createGridRootInteractionController<
  TMouseEvent,
  TWindowMouseEvent,
  TKeyboardEvent,
  TPointerEvent = TMouseEvent,
  TSurfaceMouseEvent = TMouseEvent,
  TWindowPointerEvent = TPointerEvent,
>({
  getHeaderController,
  getSurfaceController,
  getWindowDragControllers,
}: GridRootInteractionControllerInput<
  TMouseEvent,
  TWindowMouseEvent,
  TKeyboardEvent,
  TPointerEvent,
  TSurfaceMouseEvent,
  TWindowPointerEvent
>): GridRootInteractionController<
  TMouseEvent,
  TWindowMouseEvent,
  TKeyboardEvent,
  TPointerEvent,
  TSurfaceMouseEvent,
  TWindowPointerEvent
> {
  const getSurface = getSurfaceController ?? (() => null);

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
      getSurface()?.onWindowBlur();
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
    surface: {
      onContextMenu: (event) => {
        getSurface()?.onContextMenu(event);
      },
      onDoubleClick: (event) => {
        getSurface()?.onDoubleClick(event);
      },
      onPointerDown: (event) => {
        getSurface()?.onPointerDown(event);
      },
      onPointerLeave: () => {
        getSurface()?.onPointerLeave();
      },
      onPointerMove: (event) => {
        getSurface()?.onPointerMove(event);
      },
      onWindowPointerCancel: (event) => {
        getSurface()?.onWindowPointerCancel(event);
      },
      onWindowPointerMove: (event) => {
        getSurface()?.onWindowPointerMove(event);
      },
      onWindowPointerUp: (event) => {
        getSurface()?.onWindowPointerUp(event);
      },
    },
  };
}
