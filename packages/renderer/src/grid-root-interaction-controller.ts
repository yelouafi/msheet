import {
  getGridViewportScrollSnapshot,
  type GridViewportScrollHost,
  type GridViewportScrollSnapshot,
} from "./grid-client-point";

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

export type GridRootScrollSnapshot = GridViewportScrollSnapshot;
export type GridRootScrollHost = GridViewportScrollHost;

export interface GridRootScrollController {
  onScroll: GridRootEventHandler<GridRootScrollSnapshot>;
}

export interface GridRootScrollControllerInput {
  onViewportScroll: GridRootEventHandler<GridRootScrollSnapshot>;
}

export function createGridRootScrollController({
  onViewportScroll,
}: GridRootScrollControllerInput): GridRootScrollController {
  return {
    onScroll: onViewportScroll,
  };
}

export interface GridRootScrollElementController<TScrollEvent> {
  onScroll: GridRootEventHandler<TScrollEvent>;
}

export interface GridRootScrollElementControllerInput<TScrollEvent> {
  getScrollHost: (event: TScrollEvent) => GridRootScrollHost;
  scrollController: GridRootScrollController;
}

export function createGridRootScrollElementController<TScrollEvent>(
  {
    getScrollHost,
    scrollController,
  }: GridRootScrollElementControllerInput<TScrollEvent>,
): GridRootScrollElementController<TScrollEvent> {
  return {
    onScroll: (event) => {
      scrollController.onScroll(
        getGridViewportScrollSnapshot(getScrollHost(event)),
      );
    },
  };
}

export type GridRootWindowDragControllerLane =
  | "resize"
  | "tableResize"
  | "autofill";

export interface GridRootWindowDragControllerRegistry<
  TWindowMouseEvent,
  TKeyboardEvent,
> {
  autofill?:
    | GridRootWindowDragController<TWindowMouseEvent, TKeyboardEvent>
    | null;
  resize?:
    | GridRootWindowDragController<TWindowMouseEvent, TKeyboardEvent>
    | null;
  tableResize?:
    | GridRootWindowDragController<TWindowMouseEvent, TKeyboardEvent>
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
>(
  registry: GridRootWindowDragControllerRegistry<
    TWindowMouseEvent,
    TKeyboardEvent
  >,
): readonly GridRootWindowDragController<TWindowMouseEvent, TKeyboardEvent>[] {
  const controllers: GridRootWindowDragController<
    TWindowMouseEvent,
    TKeyboardEvent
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
    TKeyboardEvent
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
    | GridRootWindowDragController<TWindowMouseEvent, TKeyboardEvent>
    | null;
  resizeDragController?:
    | GridRootWindowDragController<TWindowMouseEvent, TKeyboardEvent>
    | null;
  tableResizeDragController?:
    | GridRootWindowDragController<TWindowMouseEvent, TKeyboardEvent>
    | null;
}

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

export type GridRootElementListener<TMouseEvent> = {
  handler: GridRootEventHandler<TMouseEvent>;
  type: "contextmenu" | "dblclick" | "mousedown" | "mouseleave" | "mousemove";
};

export function createGridRootElementListeners<
  TMouseEvent,
  TWindowMouseEvent,
  TKeyboardEvent,
  TPointerEvent = TMouseEvent,
  TSurfaceMouseEvent = TMouseEvent,
  TWindowPointerEvent = TPointerEvent,
>(
  controller: GridRootInteractionController<
    TMouseEvent,
    TWindowMouseEvent,
    TKeyboardEvent,
    TPointerEvent,
    TSurfaceMouseEvent,
    TWindowPointerEvent
  >,
): readonly GridRootElementListener<TMouseEvent>[] {
  return [
    {
      handler: controller.onMouseDown,
      type: "mousedown",
    },
    {
      handler: controller.onMouseMove,
      type: "mousemove",
    },
    {
      handler: controller.onMouseLeave,
      type: "mouseleave",
    },
    {
      handler: controller.onDoubleClick,
      type: "dblclick",
    },
    {
      handler: controller.onContextMenu,
      type: "contextmenu",
    },
  ];
}

export type GridRootSurfaceElementController<
  TPointerEvent,
  TSurfaceMouseEvent,
  TWindowPointerEvent,
> = GridRootSurfaceInteractionController<
  TPointerEvent,
  TSurfaceMouseEvent,
  TWindowPointerEvent
> & {
  surfaceCursor: string | null;
};

export interface GridRootSurfaceElementControllerInput<
  TMouseEvent,
  TWindowMouseEvent,
  TKeyboardEvent,
  TPointerEvent = TMouseEvent,
  TSurfaceMouseEvent = TMouseEvent,
  TWindowPointerEvent = TPointerEvent,
> {
  controller: GridRootInteractionController<
    TMouseEvent,
    TWindowMouseEvent,
    TKeyboardEvent,
    TPointerEvent,
    TSurfaceMouseEvent,
    TWindowPointerEvent
  >;
  surfaceCursor: string | null;
}

export function createGridRootSurfaceElementController<
  TMouseEvent,
  TWindowMouseEvent,
  TKeyboardEvent,
  TPointerEvent = TMouseEvent,
  TSurfaceMouseEvent = TMouseEvent,
  TWindowPointerEvent = TPointerEvent,
>({
  controller,
  surfaceCursor,
}: GridRootSurfaceElementControllerInput<
  TMouseEvent,
  TWindowMouseEvent,
  TKeyboardEvent,
  TPointerEvent,
  TSurfaceMouseEvent,
  TWindowPointerEvent
>): GridRootSurfaceElementController<
  TPointerEvent,
  TSurfaceMouseEvent,
  TWindowPointerEvent
> {
  return {
    ...controller.surface,
    surfaceCursor,
  };
}

export type GridRootGlobalListener<
  TWindowMouseEvent,
  TKeyboardEvent,
  TWindowPointerEvent,
> =
  | {
      handler: GridRootEventHandler<TWindowMouseEvent>;
      target: "document";
      type: "mousemove" | "mouseup";
    }
  | {
      handler: GridRootEventHandler<TKeyboardEvent>;
      target: "document";
      type: "keydown";
    }
  | {
      handler: GridRootEventHandler<TWindowPointerEvent>;
      target: "document";
      type: "pointermove" | "pointerup" | "pointercancel";
    }
  | {
      handler: () => void;
      target: "window";
      type: "blur";
    };

export function createGridRootGlobalListeners<
  TMouseEvent,
  TWindowMouseEvent,
  TKeyboardEvent,
  TPointerEvent = TMouseEvent,
  TSurfaceMouseEvent = TMouseEvent,
  TWindowPointerEvent = TPointerEvent,
>(
  controller: GridRootInteractionController<
    TMouseEvent,
    TWindowMouseEvent,
    TKeyboardEvent,
    TPointerEvent,
    TSurfaceMouseEvent,
    TWindowPointerEvent
  >,
): readonly GridRootGlobalListener<
  TWindowMouseEvent,
  TKeyboardEvent,
  TWindowPointerEvent
>[] {
  return [
    {
      handler: controller.onWindowMouseMove,
      target: "document",
      type: "mousemove",
    },
    {
      handler: controller.onWindowMouseUp,
      target: "document",
      type: "mouseup",
    },
    {
      handler: controller.onWindowKeyDown,
      target: "document",
      type: "keydown",
    },
    {
      handler: controller.surface.onWindowPointerMove,
      target: "document",
      type: "pointermove",
    },
    {
      handler: controller.surface.onWindowPointerUp,
      target: "document",
      type: "pointerup",
    },
    {
      handler: controller.surface.onWindowPointerCancel,
      target: "document",
      type: "pointercancel",
    },
    {
      handler: controller.onWindowBlur,
      target: "window",
      type: "blur",
    },
  ];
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
  const getWindowDragControllers = () => {
    const system = getInteractionSystem();
    if (!system) return [];
    return getGridRootWindowDragControllers(system.windowDragControllers);
  };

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
