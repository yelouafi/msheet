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
  FilterHeaderMenuModel,
  WorksheetFilterSort,
  WorksheetFilterTarget,
} from "./spreadsheet-ui-session";
import {
  createGridRendererInputFromSession,
  type GridFrameFillPreview,
  type GridRendererInput,
  type GridRendererSessionFilterHeaderMenuInput,
  type GridWindowModel,
  type TableResizePreview,
} from "./spreadsheet-ui-renderer";

export type AppGridRendererInput = GridRendererInput<
  CellReadModel,
  CellReadContext,
  WorksheetFilterTarget,
  WorksheetFilterSort,
  FilterHeaderMenuModel
>;

export type AppGridRendererFilterHeaderMenuInput =
  GridRendererSessionFilterHeaderMenuInput<WorksheetFilterTarget>;

const GRID_RENDERER_CELL_READER: GridRendererCellReader = {
  createReadContext: createGridCellReadContext,
  getCellReadModel: getGridCellReadModel,
  getCellReadModels: getGridCellReadModels,
};

export interface UseGridRendererInputOptions {
  fillPreview: GridFrameFillPreview | null;
  filterHeaderMenu: AppGridRendererFilterHeaderMenuInput | null;
  freeze: FreezePaneMetrics;
  gridWindow: GridWindowModel;
  layout: GridLayoutMetrics;
  tableResizePreview: TableResizePreview | null;
}

export function useGridRendererInput({
  fillPreview,
  filterHeaderMenu,
  freeze,
  gridWindow,
  layout,
  tableResizePreview,
}: UseGridRendererInputOptions): AppGridRendererInput {
  const rendererStoreState = useSpreadsheetStore();

  return useMemo(
    () => createGridRendererInputFromSession(gridRendererSession, {
      cells: {
        createCellSource: (cells) => createGridRendererCellSource(layout, cells),
        reader: GRID_RENDERER_CELL_READER,
      },
      filterHeaderMenu,
      fillPreview,
      freeze,
      gridWindow,
      layout,
      tableResizePreview,
    }),
    [
      fillPreview,
      filterHeaderMenu,
      freeze,
      gridWindow.renderTransaction,
      gridWindow.visibleWindow,
      layout,
      rendererStoreState,
      tableResizePreview,
    ],
  );
}
