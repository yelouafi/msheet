import { useMemo } from "react";
import type { FreezePaneMetrics } from "./freeze-pane-layout";
import {
  createGridFrameModelFromSections,
  createGridInteractionFrameModelFromSections,
} from "./grid-frame-adapter";
import type {
  GridFrameCellsSource,
  GridFrameHeaderSource,
  GridFrameOverlaySource,
  GridFrameTableSource,
} from "./grid-frame-source";
import type {
  GridFrameModel,
  GridInteractionFrameModel,
  GridRenderTransaction,
  TableResizePreview,
} from "./spreadsheet-ui-renderer";
import type {
  GridLayoutMetrics,
  GridWindow,
} from "./spreadsheet-ui-layout";
import type { AutofillPlan } from "./spreadsheet-ui-session";

interface UseGridFrameModelInput {
  cells: GridFrameCellsSource;
  fillPreview: AutofillPlan | null;
  freeze: FreezePaneMetrics;
  headers: GridFrameHeaderSource;
  layout: GridLayoutMetrics;
  overlays: GridFrameOverlaySource;
  renderTransaction: GridRenderTransaction;
  tables: GridFrameTableSource;
  tableResizePreview: TableResizePreview | null;
  visibleWindow: GridWindow;
}

interface UseGridInteractionFrameModelInput {
  layout: GridLayoutMetrics;
  overlays: GridFrameOverlaySource;
  renderTransaction: GridRenderTransaction;
  tables: GridFrameTableSource;
  tableResizePreview: TableResizePreview | null;
}

export function useGridFrameModel({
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
}: UseGridFrameModelInput): GridFrameModel {
  return useMemo(
    () => createGridFrameModelFromSections({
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

export function useGridInteractionFrameModel({
  layout,
  overlays,
  renderTransaction,
  tables,
  tableResizePreview,
}: UseGridInteractionFrameModelInput): GridInteractionFrameModel {
  return useMemo(
    () => createGridInteractionFrameModelFromSections({
      layout,
      overlays,
      renderTransaction,
      tables,
      tableResizePreview,
    }),
    [
      layout,
      overlays,
      renderTransaction,
      tables,
      tableResizePreview,
    ],
  );
}
