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
  GridRenderTransaction,
  TableResizePreview,
} from "./spreadsheet-ui-renderer";
import type {
  GridLayoutMetrics,
  GridWindow,
} from "./spreadsheet-ui-layout";

interface UseGridFrameModelsInput {
  cells: GridFrameCellsSource;
  fillPreview: GridFrameFillPreview | null;
  freeze: FreezePaneMetrics;
  headers: GridFrameHeaderSource;
  layout: GridLayoutMetrics;
  overlays: GridFrameOverlaySource;
  renderTransaction: GridRenderTransaction;
  tables: GridFrameTableSource;
  tableResizePreview: TableResizePreview | null;
  visibleWindow: GridWindow;
}

export function useGridFrameModelsFromSections({
  cells,
  fillPreview,
  freeze,
  headers,
  layout,
  overlays,
  renderTransaction,
  tables,
  tableResizePreview,
  visibleWindow,
}: UseGridFrameModelsInput): GridFrameModels {
  return useMemo(
    () => createGridFrameModelsFromSections({
      cells,
      freeze,
      fillPreview,
      headers,
      layout,
      overlays,
      renderTransaction,
      tables,
      tableResizePreview,
      visibleWindow,
    }),
    [
      cells,
      fillPreview,
      freeze,
      headers,
      layout,
      overlays,
      renderTransaction,
      tables,
      tableResizePreview,
      visibleWindow,
    ],
  );
}
