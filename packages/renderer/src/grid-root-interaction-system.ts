export type GridRootEventHandler<TEvent> = (event: TEvent) => void;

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
  TWindowPointerEvent = TWindowMouseEvent,
> {
  onWindowBlur?: () => void;
  onWindowKeyDown?: GridRootEventHandler<TKeyboardEvent>;
  onWindowMouseMove?: GridRootEventHandler<TWindowMouseEvent>;
  onWindowMouseUp?: GridRootEventHandler<TWindowMouseEvent>;
  onWindowPointerCancel?: GridRootEventHandler<TWindowPointerEvent>;
  onWindowPointerMove?: GridRootEventHandler<TWindowPointerEvent>;
  onWindowPointerUp?: GridRootEventHandler<TWindowPointerEvent>;
}

export type GridRootWindowDragControllerLane =
  | "resize"
  | "tableResize"
  | "autofill";

export interface GridRootWindowDragControllerRegistry<
  TWindowMouseEvent,
  TKeyboardEvent,
  TWindowPointerEvent = TWindowMouseEvent,
> {
  autofill?:
    | GridRootWindowDragController<
      TWindowMouseEvent,
      TKeyboardEvent,
      TWindowPointerEvent
    >
    | null;
  resize?:
    | GridRootWindowDragController<
      TWindowMouseEvent,
      TKeyboardEvent,
      TWindowPointerEvent
    >
    | null;
  tableResize?:
    | GridRootWindowDragController<
      TWindowMouseEvent,
      TKeyboardEvent,
      TWindowPointerEvent
    >
    | null;
}

const GRID_ROOT_WINDOW_DRAG_CONTROLLER_ORDER:
  readonly GridRootWindowDragControllerLane[] = [
    "resize",
    "tableResize",
    "autofill",
  ];

export function getGridRootWindowDragControllers<
  TWindowMouseEvent,
  TKeyboardEvent,
  TWindowPointerEvent = TWindowMouseEvent,
>(
  registry: GridRootWindowDragControllerRegistry<
    TWindowMouseEvent,
    TKeyboardEvent,
    TWindowPointerEvent
  >,
): readonly GridRootWindowDragController<
  TWindowMouseEvent,
  TKeyboardEvent,
  TWindowPointerEvent
>[] {
  const controllers: GridRootWindowDragController<
    TWindowMouseEvent,
    TKeyboardEvent,
    TWindowPointerEvent
  >[] = [];
  for (const lane of GRID_ROOT_WINDOW_DRAG_CONTROLLER_ORDER) {
    const controller = registry[lane];
    if (controller) {
      controllers.push(controller);
    }
  }
  return controllers;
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
  windowDragControllers: GridRootWindowDragControllerRegistry<
    TWindowMouseEvent,
    TKeyboardEvent,
    TWindowPointerEvent
  >;
}

export interface GridRootInteractionSystemInput<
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
  autofillDragController?:
    | GridRootWindowDragController<
      TWindowMouseEvent,
      TKeyboardEvent,
      TWindowPointerEvent
    >
    | null;
  resizeDragController?:
    | GridRootWindowDragController<
      TWindowMouseEvent,
      TKeyboardEvent,
      TWindowPointerEvent
    >
    | null;
  tableResizeDragController?:
    | GridRootWindowDragController<
      TWindowMouseEvent,
      TKeyboardEvent,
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
  autofillDragController,
  header,
  resizeDragController,
  surface,
  tableResizeDragController,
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
    windowDragControllers: {
      autofill: autofillDragController,
      resize: resizeDragController,
      tableResize: tableResizeDragController,
    },
  };
}
