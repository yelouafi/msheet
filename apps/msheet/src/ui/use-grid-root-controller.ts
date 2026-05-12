import {
  useEffect,
  useMemo,
  useRef,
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
  getGridRootElementProps,
  syncGridRootFocus,
  type GridRootKeyboardClipboardHandlers,
} from "./grid-dom-bridge";
import type {
  GridRootInteractionController,
  GridRootInteractionSystem,
  GridRootSurfaceController,
} from "./use-grid-root-interaction-system";

interface UseGridRootControllerOptions {
  editingCell: CellCoord | null;
  gridRef: RefObject<HTMLDivElement | null>;
  interactionSystem?: GridRootInteractionSystem;
  keyboardClipboardHandlers: GridRootKeyboardClipboardHandlers;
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
    syncGridRootFocus({
      gridRef,
      isEditingCell: editingCell !== null,
    });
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
  const rootProps = useMemo(
    () =>
      getGridRootElementProps({
        gridRef,
        keyboardClipboardHandlers,
        onScroll,
        rootElementListeners,
      }),
    [
      gridRef,
      keyboardClipboardHandlers,
      onScroll,
      rootElementListeners,
    ],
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
    rootProps,
    surfaceController: rootSurfaceController,
  };
}
