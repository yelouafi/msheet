import {
  type GridRuntimeKeyboardClipboardController as RendererGridRuntimeKeyboardClipboardController,
  type GridRootInteractionController as RendererGridRootInteractionController,
  type GridRootScrollController as RendererGridRootScrollController,
  type GridRootScrollInteractionController as RendererGridRootScrollInteractionController,
  type GridRootScrollSnapshot as RendererGridRootScrollSnapshot,
  type GridRootInteractionSystem as RendererGridRootInteractionSystem,
  type GridRootSurfaceElementController as RendererGridRootSurfaceElementController,
  type GridRootWindowDragController as RendererGridRootWindowDragController,
} from "./spreadsheet-ui-renderer";

type GridRootMouseEvent = MouseEvent;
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
export type GridRootKeyboardClipboardController =
  RendererGridRuntimeKeyboardClipboardController<
    GridRootKeyboardEvent,
    ClipboardEvent
  >;
export type GridRootScrollController = RendererGridRootScrollController;
export type GridRootScrollInteractionController =
  RendererGridRootScrollInteractionController;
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
