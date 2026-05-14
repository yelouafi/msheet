import { useMemo } from "react";
import {
  createGridCellReadContext,
  getGridCellReadModel,
  getGridCellReadModels,
} from "../store/grid-read-model";
import { gridRendererSession } from "../store/grid-renderer-session";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import type { FreezePaneMetrics } from "./freeze-pane-layout";
import {
  createGridRendererCellSource,
  type GridRendererCellReader,
} from "./grid-renderer-cell-source";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import type {
  CellReadContext,
  CellReadModel,
  WorksheetFilterSort,
  WorksheetFilterTarget,
} from "./spreadsheet-ui-session";
import {
  createGridRendererInputFromSession,
  type GridFrameFillPreview,
  type GridRendererInput,
  type GridRendererInputSheetOverlays,
  type GridWindowModel,
  type TableResizePreview,
} from "./spreadsheet-ui-renderer";

export type AppGridRendererInput = GridRendererInput<
  CellReadModel,
  CellReadContext,
  WorksheetFilterTarget,
  WorksheetFilterSort
>;

export type AppGridRendererInputSheetOverlays = GridRendererInputSheetOverlays<
  WorksheetFilterTarget,
  WorksheetFilterSort
>;

const GRID_RENDERER_CELL_READER: GridRendererCellReader = {
  createReadContext: createGridCellReadContext,
  getCellReadModel: getGridCellReadModel,
  getCellReadModels: getGridCellReadModels,
};

export interface UseGridRendererInputOptions {
  fillPreview: GridFrameFillPreview | null;
  freeze: FreezePaneMetrics;
  gridWindow: GridWindowModel;
  layout: GridLayoutMetrics;
  sheetOverlays: AppGridRendererInputSheetOverlays;
  tableResizePreview: TableResizePreview | null;
}

export function useGridRendererInput({
  fillPreview,
  freeze,
  gridWindow,
  layout,
  sheetOverlays,
  tableResizePreview,
}: UseGridRendererInputOptions): AppGridRendererInput {
  const rendererStoreState = useSpreadsheetStore();

  return useMemo(
    () => createGridRendererInputFromSession(gridRendererSession, {
      cells: {
        createCellSource: (cells) => createGridRendererCellSource(layout, cells),
        reader: GRID_RENDERER_CELL_READER,
      },
      fillPreview,
      freeze,
      gridWindow,
      layout,
      sheetOverlays,
      tableResizePreview,
    }),
    [
      fillPreview,
      freeze,
      gridWindow.renderTransaction,
      gridWindow.visibleWindow,
      layout,
      rendererStoreState,
      sheetOverlays,
      tableResizePreview,
    ],
  );
}
