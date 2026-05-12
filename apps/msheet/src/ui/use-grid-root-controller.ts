import {
  useEffect,
  useMemo,
  useRef,
  type ClipboardEvent as ReactClipboardEvent,
  type KeyboardEvent as ReactKeyboardEvent,
  type MouseEvent as ReactMouseEvent,
  type RefObject,
} from "react";
import {
  createGridRootInteractionController,
  type GridRootInteractionController as RendererGridRootInteractionController,
  type GridRootWindowDragController as RendererGridRootWindowDragController,
} from "./spreadsheet-ui-renderer";
import type { CellCoord } from "./spreadsheet-ui-session";
import type { GridHeaderController } from "./use-grid-header-interactions";

export type GridRootWindowDragController =
  RendererGridRootWindowDragController<MouseEvent, KeyboardEvent>;

interface GridKeyboardClipboardHandlers {
  onKeyDown: (event: ReactKeyboardEvent<HTMLDivElement>) => void;
  onCopy: (event: ReactClipboardEvent<HTMLDivElement>) => void;
  onCut: (event: ReactClipboardEvent<HTMLDivElement>) => void;
  onPaste: (event: ReactClipboardEvent<HTMLDivElement>) => void;
}

interface UseGridRootControllerOptions {
  editingCell: CellCoord | null;
  gridRef: RefObject<HTMLDivElement | null>;
  headerController?: GridHeaderController;
  keyboardClipboardHandlers: GridKeyboardClipboardHandlers;
  windowDragControllers?: readonly GridRootWindowDragController[];
  onScroll: () => void;
}

interface GridRootInteractionContext {
  headerController?: GridHeaderController;
  windowDragControllers: readonly GridRootWindowDragController[];
}

export function useGridRootController({
  editingCell,
  gridRef,
  headerController,
  keyboardClipboardHandlers,
  windowDragControllers = [],
  onScroll,
}: UseGridRootControllerOptions) {
  useEffect(() => {
    if (editingCell) return;
    gridRef.current?.focus();
  }, [editingCell, gridRef]);

  const rootInteractionContextRef = useRef<GridRootInteractionContext>({
    headerController,
    windowDragControllers,
  });
  rootInteractionContextRef.current = {
    headerController,
    windowDragControllers,
  };
  const rootInteractionController = useMemo<
    RendererGridRootInteractionController<
      ReactMouseEvent<HTMLDivElement>,
      MouseEvent,
      KeyboardEvent
    >
  >(
    () =>
      createGridRootInteractionController({
        getHeaderController: () =>
          rootInteractionContextRef.current.headerController ?? null,
        getWindowDragControllers: () =>
          rootInteractionContextRef.current.windowDragControllers,
      }),
    [],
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
      window.removeEventListener(
        "blur",
        rootInteractionController.onWindowBlur,
      );
    };
  }, [rootInteractionController]);

  return {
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
  };
}
