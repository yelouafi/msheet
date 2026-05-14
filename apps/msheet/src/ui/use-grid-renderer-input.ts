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
import { getGridRendererSessionAdapter } from "../store/grid-renderer-session-adapter";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import type {
  CellReadContext,
  CellReadModel,
  WorksheetFilterSort,
  WorksheetFilterTarget,
} from "./spreadsheet-ui-session";
import {
  createGridRendererInputFromSessionAdapter,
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
      return createGridRendererInputFromSessionAdapter({
        borderOverlayKeys: rendererParts.borderOverlayKeys,
        cells: {
          cellSource: createGridRendererCellSource(layout, rendererParts.cells),
        },
        clipboard: rendererParts.clipboard,
        fillPreview,
        freeze,
        gridWindow,
        headers: rendererParts.headers,
        layout,
        referenceHighlights: rendererParts.referenceHighlights,
        sessionAdapter: getGridRendererSessionAdapter(),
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
