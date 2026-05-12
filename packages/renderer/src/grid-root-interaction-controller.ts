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

export interface GridRootInteractionControllers<
  TMouseEvent,
  TWindowMouseEvent,
  TPointerEvent,
  TSurfaceMouseEvent,
  TWindowPointerEvent,
> {
  header: GridRootHeaderController<TMouseEvent, TWindowMouseEvent>;
  surface: GridRootSurfaceController<
    TPointerEvent,
    TSurfaceMouseEvent,
    TWindowPointerEvent
  >;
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

export interface GridRootInteractionSystem<
  TMouseEvent,
  TWindowMouseEvent,
  TKeyboardEvent,
  TPointerEvent,
  TSurfaceMouseEvent,
  TWindowPointerEvent,
> extends GridRootInteractionControllers<
    TMouseEvent,
    TWindowMouseEvent,
    TPointerEvent,
    TSurfaceMouseEvent,
    TWindowPointerEvent
  > {
  windowDragControllers: readonly GridRootWindowDragController<
    TWindowMouseEvent,
    TKeyboardEvent
  >[];
}

export type GridRootInteractionSystemInput<
  TMouseEvent,
  TWindowMouseEvent,
  TKeyboardEvent,
  TPointerEvent,
  TSurfaceMouseEvent,
  TWindowPointerEvent,
> = GridRootInteractionSystem<
    TMouseEvent,
    TWindowMouseEvent,
    TKeyboardEvent,
    TPointerEvent,
    TSurfaceMouseEvent,
    TWindowPointerEvent
  >;

export interface GridRootInteractionControllerInput<
  TMouseEvent,
  TWindowMouseEvent,
  TKeyboardEvent,
  TPointerEvent = TMouseEvent,
  TSurfaceMouseEvent = TMouseEvent,
  TWindowPointerEvent = TPointerEvent,
> {
  getInteractionSystem: () =>
    | GridRootInteractionSystem<
      TMouseEvent,
      TWindowMouseEvent,
      TKeyboardEvent,
      TPointerEvent,
      TSurfaceMouseEvent,
      TWindowPointerEvent
    >
    | null;
}

export function createGridRootInteractionSystem<
  TMouseEvent,
  TWindowMouseEvent,
  TKeyboardEvent,
  TPointerEvent,
  TSurfaceMouseEvent,
  TWindowPointerEvent,
>({
  header,
  surface,
  windowDragControllers,
}: GridRootInteractionSystemInput<
  TMouseEvent,
  TWindowMouseEvent,
  TKeyboardEvent,
  TPointerEvent,
  TSurfaceMouseEvent,
  TWindowPointerEvent
>): GridRootInteractionSystem<
  TMouseEvent,
  TWindowMouseEvent,
  TKeyboardEvent,
  TPointerEvent,
  TSurfaceMouseEvent,
  TWindowPointerEvent
> {
  return {
    header,
    surface,
    windowDragControllers,
  };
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
  getInteractionSystem,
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
  const getHeader = () => getInteractionSystem()?.header ?? null;
  const getSurface = () => getInteractionSystem()?.surface ?? null;
  const getWindowDragControllers = () =>
    getInteractionSystem()?.windowDragControllers ?? [];

  return {
    onContextMenu: (event) => {
      getHeader()?.onContextMenu(event);
    },
    onDoubleClick: (event) => {
      getHeader()?.onDoubleClick(event);
    },
    onMouseDown: (event) => {
      getHeader()?.onMouseDown(event);
    },
    onMouseLeave: () => {
      getHeader()?.onMouseLeave();
    },
    onMouseMove: (event) => {
      getHeader()?.onMouseMove(event);
    },
    onWindowBlur: () => {
      getHeader()?.onWindowBlur();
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
      getHeader()?.onWindowMouseMove(event);
      for (const controller of getWindowDragControllers()) {
        controller.onWindowMouseMove?.(event);
      }
    },
    onWindowMouseUp: (event) => {
      getHeader()?.onWindowMouseUp();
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
