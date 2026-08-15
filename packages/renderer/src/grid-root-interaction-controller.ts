import type { GridViewportScrollSnapshot } from "./grid-client-point";
import {
  getGridRootWindowDragControllers,
  type GridRootEventHandler,
  type GridRootInteractionSystem,
  type GridRootSurfaceInteractionController,
} from "./grid-root-interaction-system";
export {
  createGridRootInteractionSystem,
  getGridRootWindowDragControllers,
} from "./grid-root-interaction-system";
export type {
  GridRootHeaderController,
  GridRootInteractionControllers,
  GridRootInteractionSystem,
  GridRootInteractionSystemInput,
  GridRootSurfaceController,
  GridRootSurfaceInteractionController,
  GridRootWindowDragController,
  GridRootWindowDragControllerLane,
  GridRootWindowDragControllerRegistry,
} from "./grid-root-interaction-system";

export type GridRootScrollSnapshot = GridViewportScrollSnapshot;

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
        for (const controller of getWindowDragControllers()) {
          controller.onWindowPointerCancel?.(event);
        }
      },
      onWindowPointerMove: (event) => {
        getSurface()?.onWindowPointerMove(event);
        for (const controller of getWindowDragControllers()) {
          controller.onWindowPointerMove?.(event);
        }
      },
      onWindowPointerUp: (event) => {
        getSurface()?.onWindowPointerUp(event);
        for (const controller of getWindowDragControllers()) {
          controller.onWindowPointerUp?.(event);
        }
      },
    },
  };
}
