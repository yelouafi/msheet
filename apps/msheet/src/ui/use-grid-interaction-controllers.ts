import { useMemo, type RefObject } from "react";
import type { GridContextMenuState } from "./grid-context-menu-types";
import {
  useGridHeaderInteractions,
  type GridHeaderController,
  type GridHeaderResizeController,
} from "./use-grid-header-interactions";
import {
  useGridSurfaceController,
  type GridSurfaceController,
  type GridSurfaceInteractionInput,
} from "./use-grid-surface-controller";

interface UseGridInteractionControllersOptions {
  gridRef: RefObject<HTMLDivElement | null>;
  surfaceInteraction: GridSurfaceInteractionInput;
  onCloseContextMenu: () => void;
  onOpenContextMenu: (state: GridContextMenuState) => void;
  resizeController: GridHeaderResizeController;
}

export interface GridInteractionControllers {
  header: GridHeaderController;
  surface: GridSurfaceController;
}

export function useGridInteractionControllers({
  gridRef,
  surfaceInteraction,
  onCloseContextMenu,
  onOpenContextMenu,
  resizeController,
}: UseGridInteractionControllersOptions): GridInteractionControllers {
  const {
    cols,
    interactionResolver,
    rows,
  } = surfaceInteraction;
  const header = useGridHeaderInteractions({
    gridRef,
    interactionResolver,
    rows,
    cols,
    onOpenContextMenu,
    resizeController,
  });
  const surface = useGridSurfaceController({
    gridRef,
    interaction: surfaceInteraction,
    onCloseContextMenu,
    onOpenContextMenu,
  });

  return useMemo(
    () => ({
      header,
      surface,
    }),
    [
      header,
      surface,
    ],
  );
}
