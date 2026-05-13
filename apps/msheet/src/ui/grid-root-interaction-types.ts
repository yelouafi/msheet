import {
  type MouseEvent as ReactMouseEvent,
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
type GridRootWindowMouseEvent = MouseEvent;
type GridRootKeyboardEvent = KeyboardEvent;
type GridRootWindowPointerEvent = PointerEvent;
export type GridRootSurfacePointerEvent = PointerEvent & {
  currentTarget: HTMLElement;
};
export type GridRootSurfaceMouseEvent = MouseEvent;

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
  GridRootSurfacePointerEvent,
  GridRootSurfaceMouseEvent,
  GridRootWindowPointerEvent
>;
export type GridRootInteractionController = RendererGridRootInteractionController<
  GridRootMouseEvent,
  GridRootWindowMouseEvent,
  GridRootKeyboardEvent,
  GridRootSurfacePointerEvent,
  GridRootSurfaceMouseEvent,
  GridRootWindowPointerEvent
>;
export type GridRootSurfaceController = RendererGridRootSurfaceElementController<
  GridRootSurfacePointerEvent,
  GridRootSurfaceMouseEvent,
  GridRootWindowPointerEvent
>;
