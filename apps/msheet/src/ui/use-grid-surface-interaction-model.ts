import { useMemo, type RefObject } from "react";
import type {
  CellReadContext,
  CellReadModel,
  SpreadsheetTable,
} from "./spreadsheet-ui-session";
import type {
  GridInteractionFrameModel,
  GridRendererSnapshot,
} from "./spreadsheet-ui-renderer";
import {
  useGridInteractionResolver,
  type GridCellPointResolver,
  type GridSheetPointResolver,
} from "./use-grid-interaction-resolver";
import type { GridSurfaceInteractionInput } from "./use-grid-surface-controller";

interface UseGridSurfaceInteractionModelInput {
  cols: number;
  getCellFromPoint: GridCellPointResolver;
  getSheetPointFromPoint: GridSheetPointResolver;
  gridRef: RefObject<HTMLDivElement | null>;
  interactionFrameModel: GridInteractionFrameModel;
  rendererSnapshot: GridRendererSnapshot<CellReadModel, CellReadContext>;
  rows: number;
  startFillDrag: () => boolean;
  startTableResizeDrag: (table: SpreadsheetTable) => boolean;
}

export interface GridSurfaceInteractionModel {
  surfaceInteraction: GridSurfaceInteractionInput;
}

export function useGridSurfaceInteractionModel({
  cols,
  getCellFromPoint,
  getSheetPointFromPoint,
  gridRef,
  interactionFrameModel,
  rendererSnapshot,
  rows,
  startFillDrag,
  startTableResizeDrag,
}: UseGridSurfaceInteractionModelInput): GridSurfaceInteractionModel {
  const interactionResolver = useGridInteractionResolver({
    getSheetPointFromPoint,
    gridRef,
    interactionFrameModel,
  });
  const selection = rendererSnapshot.overlays.fill.selection;
  const surfaceInteraction = useMemo<GridSurfaceInteractionInput>(
    () => ({
      cols,
      getCellFromPoint,
      interactionResolver,
      rows,
      selection,
      startFillDrag,
      startTableResizeDrag,
    }),
    [
      cols,
      getCellFromPoint,
      interactionResolver,
      rows,
      selection,
      startFillDrag,
      startTableResizeDrag,
    ],
  );

  return useMemo(
    () => ({
      surfaceInteraction,
    }),
    [surfaceInteraction],
  );
}
