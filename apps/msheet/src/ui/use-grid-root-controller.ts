import {
  useMemo,
  useRef,
  type RefObject,
} from "react";
import {
  createGridRootInteractionController,
  createGridRootScrollInteractionController,
  createGridRootSurfaceElementController,
  type GridRootElementHostModel,
  type GridRootVirtualScrollController,
} from "./spreadsheet-ui-renderer";
import {
  getGridRootElementProps,
} from "./grid-dom-bridge";
import type {
  GridRootInteractionController,
  GridRootKeyboardClipboardController,
  GridRootScrollController,
  GridRootInteractionSystem,
  GridRootScrollInteractionController,
  GridRootSurfaceController,
} from "./grid-root-interaction-types";

interface UseGridRootControllerOptions {
  gridRef: RefObject<HTMLDivElement | null>;
  host: GridRootElementHostModel;
  interactionSystem?: GridRootInteractionSystem;
  keyboardClipboardController: GridRootKeyboardClipboardController;
  onScrollActivity?: () => void;
  scrollbarActive?: boolean | (() => boolean);
  scrollController: GridRootScrollController;
  virtualScrollController: GridRootVirtualScrollController;
}

interface GridRootInteractionContext {
  interactionSystem?: GridRootInteractionSystem;
}

export function useGridRootController({
  gridRef,
  host,
  interactionSystem,
  keyboardClipboardController,
  onScrollActivity,
  scrollbarActive,
  scrollController,
  virtualScrollController,
}: UseGridRootControllerOptions) {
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
  const rootProps = useMemo(
    () =>
      getGridRootElementProps({
        gridRef,
        host,
      }),
    [
      gridRef,
      host,
    ],
  );
  const rootScrollInteractionController =
    useMemo<GridRootScrollInteractionController>(
      () =>
        createGridRootScrollInteractionController({
          onScrollActivity,
          scrollbarActive,
          scrollController,
          virtualScrollController,
        }),
      [
        onScrollActivity,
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

  return {
    interactionController: rootInteractionController,
    keyboardClipboardController,
    rootProps,
    scrollInteractionController: rootScrollInteractionController,
    surfaceController: rootSurfaceController,
  };
}
