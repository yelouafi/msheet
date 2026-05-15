import {
  useMemo,
  type RefObject,
} from "react";
import type { GridContextMenuRuntimeState } from "./grid-context-menu-types";
import type {
  GridRuntimeBodyOverlayInteractionHandlers,
  GridRootInteractionControllers as RendererGridRootInteractionControllers,
  GridSurfaceInteractionInput,
} from "./spreadsheet-ui-renderer";
import type {
  GridRootSurfaceMouseEvent,
  GridRootSurfacePointerEvent,
} from "./grid-root-interaction-types";
import {
  useGridHeaderInteractions,
  type GridHeaderResizeController,
} from "./use-grid-header-interactions";
import {
  useGridSurfaceController,
} from "./use-grid-surface-controller";

interface UseGridInteractionControllersOptions {
  bodyOverlay: GridRuntimeBodyOverlayInteractionHandlers<
    GridRootSurfacePointerEvent
  >;
  gridRef: RefObject<HTMLDivElement | null>;
  surfaceInteraction: GridSurfaceInteractionInput;
  onCloseContextMenu: () => void;
  onOpenContextMenu: (state: GridContextMenuRuntimeState) => void;
  resizeController: GridHeaderResizeController;
}

export type GridInteractionControllers = RendererGridRootInteractionControllers<
  MouseEvent,
  MouseEvent,
  GridRootSurfacePointerEvent,
  GridRootSurfaceMouseEvent,
  PointerEvent
>;

export function useGridInteractionControllers({
  bodyOverlay,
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
    bodyOverlay,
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
      bodyOverlay,
      header,
      surface,
    ],
  );
}
