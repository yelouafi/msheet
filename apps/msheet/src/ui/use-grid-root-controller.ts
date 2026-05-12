import {
  useEffect,
  useMemo,
  useRef,
  type ClipboardEvent as ReactClipboardEvent,
  type HTMLAttributes,
  type KeyboardEvent as ReactKeyboardEvent,
  type RefObject,
} from "react";
import {
  createGridRootElementListeners,
  createGridRootGlobalListeners,
  createGridRootInteractionController,
} from "./spreadsheet-ui-renderer";
import type { CellCoord } from "./spreadsheet-ui-session";
import type {
  GridRootElementListener,
  GridRootGlobalListener,
  GridRootInteractionController,
  GridRootInteractionSystem,
  GridRootSurfaceController,
} from "./use-grid-root-interaction-system";

interface GridKeyboardClipboardHandlers {
  onKeyDown: (event: ReactKeyboardEvent<HTMLDivElement>) => void;
  onCopy: (event: ReactClipboardEvent<HTMLDivElement>) => void;
  onCut: (event: ReactClipboardEvent<HTMLDivElement>) => void;
  onPaste: (event: ReactClipboardEvent<HTMLDivElement>) => void;
}

interface UseGridRootControllerOptions {
  editingCell: CellCoord | null;
  gridRef: RefObject<HTMLDivElement | null>;
  interactionSystem?: GridRootInteractionSystem;
  keyboardClipboardHandlers: GridKeyboardClipboardHandlers;
  onScroll: () => void;
}

interface GridRootInteractionContext {
  interactionSystem?: GridRootInteractionSystem;
}

type GridRootElementListenerProps = Pick<
  HTMLAttributes<HTMLDivElement>,
  | "onContextMenu"
  | "onDoubleClick"
  | "onMouseDown"
  | "onMouseLeave"
  | "onMouseMove"
>;

function getGridRootElementListenerProps(
  listeners: readonly GridRootElementListener[],
): GridRootElementListenerProps {
  const props: Partial<GridRootElementListenerProps> = {};

  for (const listener of listeners) {
    switch (listener.type) {
      case "contextmenu":
        props.onContextMenu = listener.handler;
        break;
      case "dblclick":
        props.onDoubleClick = listener.handler;
        break;
      case "mousedown":
        props.onMouseDown = listener.handler;
        break;
      case "mouseleave":
        props.onMouseLeave = listener.handler;
        break;
      case "mousemove":
        props.onMouseMove = listener.handler;
        break;
    }
  }

  return props as GridRootElementListenerProps;
}

function getGridRootGlobalListenerTarget(
  target: GridRootGlobalListener["target"],
) {
  return target === "document" ? document : window;
}

function addGridRootGlobalListener(listener: GridRootGlobalListener) {
  getGridRootGlobalListenerTarget(listener.target).addEventListener(
    listener.type,
    listener.handler as EventListener,
  );
}

function removeGridRootGlobalListener(listener: GridRootGlobalListener) {
  getGridRootGlobalListenerTarget(listener.target).removeEventListener(
    listener.type,
    listener.handler as EventListener,
  );
}

export function useGridRootController({
  editingCell,
  gridRef,
  interactionSystem,
  keyboardClipboardHandlers,
  onScroll,
}: UseGridRootControllerOptions) {
  useEffect(() => {
    if (editingCell) return;
    gridRef.current?.focus();
  }, [editingCell, gridRef]);

  const rootInteractionContextRef = useRef<GridRootInteractionContext>({
    interactionSystem,
  });
  rootInteractionContextRef.current = {
    interactionSystem,
  };
  const rootInteractionController = useMemo<GridRootInteractionController>(
    () =>
      createGridRootInteractionController({
        getInteractionSystem: () =>
          rootInteractionContextRef.current.interactionSystem ?? null,
      }),
    [],
  );
  const rootGlobalListeners = useMemo(
    () => createGridRootGlobalListeners(rootInteractionController),
    [rootInteractionController],
  );
  const rootElementListeners = useMemo(
    () => createGridRootElementListeners(rootInteractionController),
    [rootInteractionController],
  );
  const rootElementListenerProps = useMemo(
    () => getGridRootElementListenerProps(rootElementListeners),
    [rootElementListeners],
  );
  const currentSurfaceCursor =
    interactionSystem?.surface.surfaceCursor ?? null;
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
    for (const listener of rootGlobalListeners) {
      addGridRootGlobalListener(listener);
    }

    return () => {
      for (const listener of rootGlobalListeners) {
        removeGridRootGlobalListener(listener);
      }
    };
  }, [rootGlobalListeners]);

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
      ...rootElementListenerProps,
      onScroll,
    },
    surfaceController: rootSurfaceController,
  };
}
