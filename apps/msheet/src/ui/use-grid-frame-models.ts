import { useMemo } from "react";
import type { FreezePaneMetrics } from "./freeze-pane-layout";
import {
  createGridFrameModelFromSource,
  createGridInteractionFrameModelFromSource,
} from "./grid-frame-adapter";
import type { GridFrameSource } from "./grid-frame-source";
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
  fillPreview: AutofillPlan | null;
  freeze: FreezePaneMetrics;
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
  source: GridFrameSource;
  tableResizePreview: TableResizePreview | null;
  visibleWindow: GridWindow;
}

interface UseGridInteractionFrameModelInput {
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
  source: GridFrameSource;
  tableResizePreview: TableResizePreview | null;
}

export function useGridFrameModel({
  fillPreview,
  freeze,
  layout,
  renderTransaction,
  source,
  tableResizePreview,
  visibleWindow,
}: UseGridFrameModelInput): GridFrameModel {
  return useMemo(
    () => createGridFrameModelFromSource({
      freeze,
      fillPreview,
      layout,
      renderTransaction,
      source,
      tableResizePreview,
      visibleWindow,
    }),
    [
      fillPreview,
      freeze,
      layout,
      renderTransaction,
      source,
      tableResizePreview,
      visibleWindow,
    ],
  );
}

export function useGridInteractionFrameModel({
  layout,
  renderTransaction,
  source,
  tableResizePreview,
}: UseGridInteractionFrameModelInput): GridInteractionFrameModel {
  return useMemo(
    () => createGridInteractionFrameModelFromSource({
      layout,
      renderTransaction,
      source,
      tableResizePreview,
    }),
    [
      layout,
      renderTransaction,
      source.overlays.fill,
      source.tables.model,
      tableResizePreview,
    ],
  );
}
