import { useMemo } from "react";
import type { FreezePaneMetrics } from "./freeze-pane-layout";
import {
  createGridFrameModelsFromSections,
} from "./grid-frame-adapter";
import type {
  GridFrameCellsSource,
  GridFrameHeaderSource,
  GridFrameOverlaySource,
  GridFrameTableSource,
} from "./grid-frame-source";
import type {
  GridFrameFillPreview,
  GridFrameModels,
  GridWindowModel,
  TableResizePreview,
} from "./spreadsheet-ui-renderer";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";

interface UseGridFrameModelsInput {
  cells: GridFrameCellsSource;
  fillPreview: GridFrameFillPreview | null;
  freeze: FreezePaneMetrics;
  gridWindow: GridWindowModel;
  headers: GridFrameHeaderSource;
  layout: GridLayoutMetrics;
  overlays: GridFrameOverlaySource;
  tables: GridFrameTableSource;
  tableResizePreview: TableResizePreview | null;
}

export function useGridFrameModelsFromSections({
  cells,
  fillPreview,
  freeze,
  gridWindow,
  headers,
  layout,
  overlays,
  tables,
  tableResizePreview,
}: UseGridFrameModelsInput): GridFrameModels {
  return useMemo(
    () => createGridFrameModelsFromSections({
      cells,
      freeze,
      fillPreview,
      gridWindow,
      headers,
      layout,
      overlays,
      tables,
      tableResizePreview,
    }),
    [
      cells,
      fillPreview,
      freeze,
      gridWindow,
      headers,
      layout,
      overlays,
      tables,
      tableResizePreview,
    ],
  );
}
