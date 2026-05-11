import { useMemo } from "react";
import type { FreezePaneMetrics } from "./freeze-pane-layout";
import {
  createGridFrameSnapshotFromSource,
  createGridInteractionFrameFromSource,
} from "./grid-frame-adapter";
import type { GridFrameSource } from "./grid-frame-source";
import type {
  GridFrameSnapshot,
  GridInteractionFrameModel,
  GridRenderTransaction,
  TableResizePreview,
} from "./spreadsheet-ui-renderer";
import type {
  GridLayoutMetrics,
  GridWindow,
} from "./spreadsheet-ui-layout";
import type { AutofillPlan } from "./spreadsheet-ui-session";

interface GridFrameSnapshotInput {
  fillPreview: AutofillPlan | null;
  freeze: FreezePaneMetrics;
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
  source: GridFrameSource;
  tableResizePreview: TableResizePreview | null;
  visibleWindow: GridWindow;
}

interface GridInteractionFrameSnapshotInput {
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
  source: GridFrameSource;
  tableResizePreview: TableResizePreview | null;
}

export function useGridFrameSnapshot({
  fillPreview,
  freeze,
  layout,
  renderTransaction,
  source,
  tableResizePreview,
  visibleWindow,
}: GridFrameSnapshotInput): GridFrameSnapshot {
  return useMemo(
    () => createGridFrameSnapshotFromSource({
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

export function useGridInteractionFrameSnapshot({
  layout,
  renderTransaction,
  source,
  tableResizePreview,
}: GridInteractionFrameSnapshotInput): GridInteractionFrameModel {
  return useMemo(
    () => createGridInteractionFrameFromSource({
      layout,
      renderTransaction,
      source,
      tableResizePreview,
    }),
    [
      layout,
      renderTransaction,
      source.fillModel,
      source.tableModel,
      tableResizePreview,
    ],
  );
}
