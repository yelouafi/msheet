import {
  useMemo,
  type MouseEvent as ReactMouseEvent,
  type RefObject,
} from "react";
import type { GridContextMenuState } from "./grid-context-menu-types";
import type {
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
  gridRef: RefObject<HTMLDivElement | null>;
  surfaceInteraction: GridSurfaceInteractionInput;
  onCloseContextMenu: () => void;
  onOpenContextMenu: (state: GridContextMenuState) => void;
  resizeController: GridHeaderResizeController;
}

export type GridInteractionControllers = RendererGridRootInteractionControllers<
  ReactMouseEvent<HTMLDivElement>,
  MouseEvent,
  GridRootSurfacePointerEvent,
  GridRootSurfaceMouseEvent,
  PointerEvent
>;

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
