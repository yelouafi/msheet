import {
  useMemo,
  type RefObject,
} from "react";
import type { GridContextMenuRuntimeState } from "./grid-context-menu-types";
import type {
  GridRuntimeBodyInteractionHandlers,
  GridRuntimeBodyOverlayInteractionHandlers,
  GridRuntimeTableSelectionInteractionHandlers,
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
  body: GridRuntimeBodyInteractionHandlers<GridRootSurfaceMouseEvent>;
  bodyOverlay: GridRuntimeBodyOverlayInteractionHandlers<
    GridRootSurfacePointerEvent
  >;
  gridRef: RefObject<HTMLDivElement | null>;
  surfaceInteraction: GridSurfaceInteractionInput;
  tableSelection: GridRuntimeTableSelectionInteractionHandlers<
    GridRootSurfacePointerEvent,
    GridRootSurfaceMouseEvent
  >;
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
  body,
  bodyOverlay,
  gridRef,
  surfaceInteraction,
  tableSelection,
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
    body,
    bodyOverlay,
    gridRef,
    interaction: surfaceInteraction,
    tableSelection,
    onCloseContextMenu,
  });

  return useMemo(
    () => ({
      header,
      surface,
    }),
    [
      body,
      bodyOverlay,
      header,
      surface,
      tableSelection,
    ],
  );
}
