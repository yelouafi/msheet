import {
  type MouseEvent as ReactMouseEvent,
  type PointerEvent as ReactPointerEvent,
} from "react";
import {
  type GridRootElementListener as RendererGridRootElementListener,
  type GridRootGlobalListener as RendererGridRootGlobalListener,
  type GridRootInteractionController as RendererGridRootInteractionController,
  type GridRootScrollController as RendererGridRootScrollController,
  type GridRootScrollSnapshot as RendererGridRootScrollSnapshot,
  type GridRootInteractionSystem as RendererGridRootInteractionSystem,
  type GridRootSurfaceElementController as RendererGridRootSurfaceElementController,
  type GridRootWindowDragController as RendererGridRootWindowDragController,
} from "./spreadsheet-ui-renderer";

type GridRootMouseEvent = ReactMouseEvent<HTMLDivElement>;
type GridRootSurfaceMouseEvent = ReactMouseEvent<HTMLElement>;
type GridRootPointerEvent = ReactPointerEvent<HTMLElement>;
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
export type GridRootScrollController = RendererGridRootScrollController;
export type GridRootScrollSnapshot = RendererGridRootScrollSnapshot;
export type GridRootInteractionSystem = RendererGridRootInteractionSystem<
  GridRootMouseEvent,
  GridRootWindowMouseEvent,
  GridRootKeyboardEvent,
  GridRootPointerEvent,
  GridRootSurfaceMouseEvent,
  GridRootWindowPointerEvent
>;
export type GridRootInteractionController = RendererGridRootInteractionController<
  GridRootMouseEvent,
  GridRootWindowMouseEvent,
  GridRootKeyboardEvent,
  GridRootPointerEvent,
  GridRootSurfaceMouseEvent,
  GridRootWindowPointerEvent
>;
export type GridRootSurfaceController = RendererGridRootSurfaceElementController<
  GridRootPointerEvent,
  GridRootSurfaceMouseEvent,
  GridRootWindowPointerEvent
>;
