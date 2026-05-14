import { useMemo } from "react";
import { useShallow } from "zustand/react/shallow";
import {
  createGridCellReadContext,
  getGridCellReadModel,
  getGridCellReadModels,
} from "../store/grid-read-model";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import type { FreezePaneMetrics } from "./freeze-pane-layout";
import {
  createGridRendererCellSource,
  type GridRendererCellReader,
} from "./grid-renderer-cell-source";
import { selectGridRendererStoreAdapter } from "./grid-renderer-store-adapter";
import { selectGridRendererStoreInput } from "./grid-renderer-store-input-selector";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import type {
  CellReadContext,
  CellReadModel,
  SpreadsheetTable,
  SpreadsheetTableTotalFunction,
  WorksheetFilterSort,
  WorksheetFilterTarget,
} from "./spreadsheet-ui-session";
import {
  createGridRendererInput,
  type GridFrameFillPreview,
  type GridRendererInput,
  type GridRendererInputSheetOverlays,
  type GridWindowModel,
  type TableResizePreview,
} from "./spreadsheet-ui-renderer";
import { useGridRendererDerivedInput } from "./use-grid-renderer-derived-input";

export type AppGridRendererInput = GridRendererInput<
  CellReadModel,
  CellReadContext,
  WorksheetFilterTarget,
  WorksheetFilterSort,
  SpreadsheetTableTotalFunction,
  SpreadsheetTable
>;

export type AppGridRendererInputSheetOverlays = GridRendererInputSheetOverlays<
  WorksheetFilterTarget,
  WorksheetFilterSort,
  SpreadsheetTableTotalFunction,
  SpreadsheetTable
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
  const storeInput = useSpreadsheetStore(
    useShallow(selectGridRendererStoreInput),
  );
  const derivedInput = useGridRendererDerivedInput();

  return useMemo(
    () => {
      const rendererParts = selectGridRendererStoreAdapter({
        ...storeInput,
        ...derivedInput,
      }, {
        reader: GRID_RENDERER_CELL_READER,
      });

      return createGridRendererInput({
        ...rendererParts,
        cells: {
          cellSource: createGridRendererCellSource(layout, rendererParts.cells),
        },
        fillPreview,
        freeze,
        gridWindow,
        layout,
        sheetOverlays,
        tableResizePreview,
      });
    },
    [
      derivedInput,
      fillPreview,
      freeze,
      gridWindow.renderTransaction,
      gridWindow.visibleWindow,
      layout,
      sheetOverlays,
      storeInput,
      tableResizePreview,
    ],
  );
}
