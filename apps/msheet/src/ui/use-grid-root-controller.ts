import {
  useEffect,
  useMemo,
  useRef,
  type ClipboardEvent as ReactClipboardEvent,
  type KeyboardEvent as ReactKeyboardEvent,
  type RefObject,
} from "react";
import {
  createGridRootElementListeners,
  createGridRootGlobalListeners,
  createGridRootInteractionController,
  createGridRootSurfaceElementController,
} from "./spreadsheet-ui-renderer";
import type { CellCoord } from "./spreadsheet-ui-session";
import {
  attachGridRootGlobalListeners,
  getGridRootElementListenerProps,
} from "./grid-root-controller-adapter";
import type {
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
    () =>
      createGridRootSurfaceElementController({
        controller: rootInteractionController,
        surfaceCursor: currentSurfaceCursor,
      }),
    [
      currentSurfaceCursor,
      rootInteractionController,
    ],
  );

  useEffect(() => {
    return attachGridRootGlobalListeners(rootGlobalListeners);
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
