import {
  useEffect,
  useMemo,
  useRef,
  type ClipboardEvent as ReactClipboardEvent,
  type KeyboardEvent as ReactKeyboardEvent,
  type MouseEvent as ReactMouseEvent,
  type PointerEvent as ReactPointerEvent,
  type RefObject,
} from "react";
import {
  createGridRootInteractionController,
  type GridRootInteractionController as RendererGridRootInteractionController,
  type GridRootSurfaceInteractionController as RendererGridRootSurfaceInteractionController,
  type GridRootWindowDragController as RendererGridRootWindowDragController,
} from "./spreadsheet-ui-renderer";
import type { CellCoord } from "./spreadsheet-ui-session";
import type { GridInteractionControllers } from "./use-grid-interaction-controllers";

export type GridRootWindowDragController =
  RendererGridRootWindowDragController<MouseEvent, KeyboardEvent>;
export type GridRootSurfaceController =
  RendererGridRootSurfaceInteractionController<
    ReactPointerEvent<HTMLDivElement>,
    ReactMouseEvent<HTMLDivElement>,
    PointerEvent
  > & {
    surfaceCursor: string | null;
  };

interface GridKeyboardClipboardHandlers {
  onKeyDown: (event: ReactKeyboardEvent<HTMLDivElement>) => void;
  onCopy: (event: ReactClipboardEvent<HTMLDivElement>) => void;
  onCut: (event: ReactClipboardEvent<HTMLDivElement>) => void;
  onPaste: (event: ReactClipboardEvent<HTMLDivElement>) => void;
}

interface UseGridRootControllerOptions {
  editingCell: CellCoord | null;
  gridRef: RefObject<HTMLDivElement | null>;
  interactionControllers?: GridInteractionControllers;
  keyboardClipboardHandlers: GridKeyboardClipboardHandlers;
  windowDragControllers?: readonly GridRootWindowDragController[];
  onScroll: () => void;
}

interface GridRootInteractionContext {
  interactionControllers?: GridInteractionControllers;
  windowDragControllers: readonly GridRootWindowDragController[];
}

export function useGridRootController({
  editingCell,
  gridRef,
  interactionControllers,
  keyboardClipboardHandlers,
  windowDragControllers = [],
  onScroll,
}: UseGridRootControllerOptions) {
  useEffect(() => {
    if (editingCell) return;
    gridRef.current?.focus();
  }, [editingCell, gridRef]);

  const rootInteractionContextRef = useRef<GridRootInteractionContext>({
    interactionControllers,
    windowDragControllers,
  });
  rootInteractionContextRef.current = {
    interactionControllers,
    windowDragControllers,
  };
  const rootInteractionController = useMemo<
    RendererGridRootInteractionController<
      ReactMouseEvent<HTMLDivElement>,
      MouseEvent,
      KeyboardEvent,
      ReactPointerEvent<HTMLDivElement>,
      ReactMouseEvent<HTMLDivElement>,
      PointerEvent
    >
  >(
    () =>
      createGridRootInteractionController({
        getInteractionControllers: () =>
          rootInteractionContextRef.current.interactionControllers ?? null,
        getWindowDragControllers: () =>
          rootInteractionContextRef.current.windowDragControllers,
      }),
    [],
  );
  const currentSurfaceCursor =
    interactionControllers?.surface.surfaceCursor ?? null;
  const rootSurfaceController = useMemo<GridRootSurfaceController>(
    () => ({
      onContextMenu: rootInteractionController.surface.onContextMenu,
      onDoubleClick: rootInteractionController.surface.onDoubleClick,
      onPointerDown: rootInteractionController.surface.onPointerDown,
      onPointerLeave: rootInteractionController.surface.onPointerLeave,
      onPointerMove: rootInteractionController.surface.onPointerMove,
      onWindowPointerCancel:
        rootInteractionController.surface.onWindowPointerCancel,
      onWindowPointerMove: rootInteractionController.surface.onWindowPointerMove,
      onWindowPointerUp: rootInteractionController.surface.onWindowPointerUp,
      surfaceCursor: currentSurfaceCursor,
    }),
    [
      currentSurfaceCursor,
      rootInteractionController,
    ],
  );

  useEffect(() => {
    document.addEventListener(
      "mousemove",
      rootInteractionController.onWindowMouseMove,
    );
    document.addEventListener(
      "mouseup",
      rootInteractionController.onWindowMouseUp,
    );
    document.addEventListener(
      "keydown",
      rootInteractionController.onWindowKeyDown,
    );
    document.addEventListener(
      "pointermove",
      rootInteractionController.surface.onWindowPointerMove,
    );
    document.addEventListener(
      "pointerup",
      rootInteractionController.surface.onWindowPointerUp,
    );
    document.addEventListener(
      "pointercancel",
      rootInteractionController.surface.onWindowPointerCancel,
    );
    window.addEventListener("blur", rootInteractionController.onWindowBlur);

    return () => {
      document.removeEventListener(
        "mousemove",
        rootInteractionController.onWindowMouseMove,
      );
      document.removeEventListener(
        "mouseup",
        rootInteractionController.onWindowMouseUp,
      );
      document.removeEventListener(
        "keydown",
        rootInteractionController.onWindowKeyDown,
      );
      document.removeEventListener(
        "pointermove",
        rootInteractionController.surface.onWindowPointerMove,
      );
      document.removeEventListener(
        "pointerup",
        rootInteractionController.surface.onWindowPointerUp,
      );
      document.removeEventListener(
        "pointercancel",
        rootInteractionController.surface.onWindowPointerCancel,
      );
      window.removeEventListener(
        "blur",
        rootInteractionController.onWindowBlur,
      );
    };
  }, [rootInteractionController]);

  return {
    rootProps: {
      ref: gridRef,
      "data-testid": "grid-root",
      className: "min-w-0 flex-1 overflow-auto outline-none relative select-none",
      tabIndex: 0,
      onKeyDown: keyboardClipboardHandlers.onKeyDown,
      onCopy: keyboardClipboardHandlers.onCopy,
      onCut: keyboardClipboardHandlers.onCut,
      onPaste: keyboardClipboardHandlers.onPaste,
      onMouseDown: rootInteractionController.onMouseDown,
      onMouseMove: rootInteractionController.onMouseMove,
      onMouseLeave: rootInteractionController.onMouseLeave,
      onDoubleClick: rootInteractionController.onDoubleClick,
      onContextMenu: rootInteractionController.onContextMenu,
      onScroll,
    },
    surfaceController: rootSurfaceController,
  };
}
