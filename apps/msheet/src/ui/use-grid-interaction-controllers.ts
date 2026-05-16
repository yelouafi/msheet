import { useMemo } from "react";
import type {
  GridRuntimeBodyInteractionHandlers,
  GridRuntimeBodyOverlayInteractionHandlers,
  GridRuntimeCellPointerInteractionHandlers,
  GridRuntimeHeaderInteractionHandlers,
  GridRuntimeTableSelectionInteractionHandlers,
  GridRootInteractionControllers as RendererGridRootInteractionControllers,
} from "./spreadsheet-ui-renderer";
import type {
  GridRootSurfaceMouseEvent,
  GridRootSurfacePointerEvent,
} from "./grid-root-interaction-types";
import {
  useGridSurfaceController,
} from "./use-grid-surface-controller";

interface UseGridInteractionControllersOptions {
  body: GridRuntimeBodyInteractionHandlers<GridRootSurfaceMouseEvent>;
  bodyOverlay: GridRuntimeBodyOverlayInteractionHandlers<
    GridRootSurfacePointerEvent
  >;
  cellPointer: GridRuntimeCellPointerInteractionHandlers<
    GridRootSurfacePointerEvent,
    PointerEvent
  >;
  header: GridRuntimeHeaderInteractionHandlers<MouseEvent, MouseEvent>;
  tableSelection: GridRuntimeTableSelectionInteractionHandlers<
    GridRootSurfacePointerEvent,
    GridRootSurfaceMouseEvent
  >;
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
  cellPointer,
  header,
  tableSelection,
}: UseGridInteractionControllersOptions): GridInteractionControllers {
  const surface = useGridSurfaceController({
    body,
    bodyOverlay,
    cellPointer,
    tableSelection,
  });

  return useMemo(
    () => ({
      header,
      surface,
    }),
    [
      body,
      bodyOverlay,
      cellPointer,
      header,
      surface,
      tableSelection,
    ],
  );
}
