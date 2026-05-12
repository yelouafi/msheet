import {
  useMemo,
  type MouseEvent as ReactMouseEvent,
  type PointerEvent as ReactPointerEvent,
} from "react";
import {
  createGridRootInteractionSystem,
  type GridRootElementListener as RendererGridRootElementListener,
  type GridRootGlobalListener as RendererGridRootGlobalListener,
  type GridRootInteractionController as RendererGridRootInteractionController,
  type GridRootInteractionSystem as RendererGridRootInteractionSystem,
  type GridRootSurfaceInteractionController as RendererGridRootSurfaceInteractionController,
  type GridRootWindowDragController as RendererGridRootWindowDragController,
} from "./spreadsheet-ui-renderer";
import type { GridInteractionControllers } from "./use-grid-interaction-controllers";

type GridRootMouseEvent = ReactMouseEvent<HTMLDivElement>;
type GridRootPointerEvent = ReactPointerEvent<HTMLDivElement>;
type GridRootWindowMouseEvent = MouseEvent;
type GridRootKeyboardEvent = KeyboardEvent;
type GridRootWindowPointerEvent = PointerEvent;

export type GridRootWindowDragController =
  RendererGridRootWindowDragController<
    GridRootWindowMouseEvent,
    GridRootKeyboardEvent
  >;
export type GridRootElementListener =
  RendererGridRootElementListener<GridRootMouseEvent>;
export type GridRootGlobalListener = RendererGridRootGlobalListener<
  GridRootWindowMouseEvent,
  GridRootKeyboardEvent,
  GridRootWindowPointerEvent
>;
export type GridRootInteractionSystem = RendererGridRootInteractionSystem<
  GridRootMouseEvent,
  GridRootWindowMouseEvent,
  GridRootKeyboardEvent,
  GridRootPointerEvent,
  GridRootMouseEvent,
  GridRootWindowPointerEvent
>;
export type GridRootInteractionController = RendererGridRootInteractionController<
  GridRootMouseEvent,
  GridRootWindowMouseEvent,
  GridRootKeyboardEvent,
  GridRootPointerEvent,
  GridRootMouseEvent,
  GridRootWindowPointerEvent
>;
export type GridRootSurfaceController =
  RendererGridRootSurfaceInteractionController<
    GridRootPointerEvent,
    GridRootMouseEvent,
    GridRootWindowPointerEvent
  > & {
    surfaceCursor: string | null;
  };

interface UseGridRootInteractionSystemOptions {
  autofillDragController: GridRootWindowDragController;
  interactionControllers: GridInteractionControllers;
  resizeDragController: GridRootWindowDragController;
  tableResizeDragController: GridRootWindowDragController;
}

export function useGridRootInteractionSystem({
  autofillDragController,
  interactionControllers,
  resizeDragController,
  tableResizeDragController,
}: UseGridRootInteractionSystemOptions): GridRootInteractionSystem {
  return useMemo(
    () =>
      createGridRootInteractionSystem({
        ...interactionControllers,
        autofillDragController,
        resizeDragController,
        tableResizeDragController,
      }),
    [
      autofillDragController,
      interactionControllers,
      resizeDragController,
      tableResizeDragController,
    ],
  );
}
