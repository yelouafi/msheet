import { useMemo, type RefObject } from "react";
import type { GridContextMenuState } from "./grid-context-menu-types";
import type { GridSurfaceInteractionInput } from "./grid-surface-interaction-input";
import {
  useGridHeaderInteractions,
  type GridHeaderController,
} from "./use-grid-header-interactions";
import {
  useGridSurfaceController,
  type GridSurfaceController,
} from "./use-grid-surface-controller";

type ColumnResizeStartHandler = (col: number, startClientX: number, startWidth: number) => void;
type RowResizeStartHandler = (row: number, startClientY: number, startHeight: number) => void;

interface UseGridInteractionControllersOptions {
  gridRef: RefObject<HTMLDivElement | null>;
  surfaceInteraction: GridSurfaceInteractionInput;
  onCloseContextMenu: () => void;
  onOpenContextMenu: (state: GridContextMenuState) => void;
  onColumnResizeStart: ColumnResizeStartHandler;
  onColumnResizeAutoFit: (col: number) => void;
  onRowResizeStart: RowResizeStartHandler;
  onRowResizeAutoFit: (row: number) => void;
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
  onColumnResizeStart,
  onColumnResizeAutoFit,
  onRowResizeStart,
  onRowResizeAutoFit,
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
    onColumnResizeStart,
    onColumnResizeAutoFit,
    onRowResizeStart,
    onRowResizeAutoFit,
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
