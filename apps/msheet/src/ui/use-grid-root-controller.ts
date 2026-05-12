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
  type GridRootElementHostModel,
  type GridRootVirtualScrollController,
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
  GridRootScrollController,
  GridRootInteractionSystem,
  GridRootSurfaceController,
} from "./use-grid-root-interaction-system";

interface UseGridRootControllerOptions {
  editingCell: CellCoord | null;
  gridRef: RefObject<HTMLDivElement | null>;
  host: GridRootElementHostModel;
  interactionSystem?: GridRootInteractionSystem;
  keyboardClipboardHandlers: GridRootKeyboardClipboardHandlers;
  onScrollActivity?: () => void;
  scrollbarActive?: boolean;
  scrollController: GridRootScrollController;
  virtualScrollController: GridRootVirtualScrollController;
}

interface GridRootInteractionContext {
  interactionSystem?: GridRootInteractionSystem;
}

export function useGridRootController({
  editingCell,
  gridRef,
  host,
  interactionSystem,
  keyboardClipboardHandlers,
  onScrollActivity,
  scrollbarActive,
  scrollController,
  virtualScrollController,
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
        host,
        keyboardClipboardHandlers,
        onScrollActivity,
        rootElementListeners,
        scrollbarActive,
        scrollController,
        virtualScrollController,
      }),
    [
      gridRef,
      host,
      keyboardClipboardHandlers,
      onScrollActivity,
      rootElementListeners,
      scrollbarActive,
      scrollController,
      virtualScrollController,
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
