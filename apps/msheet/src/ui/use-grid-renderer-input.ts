import { useMemo } from "react";
import type { FreezePaneMetrics } from "./freeze-pane-layout";
import { createGridRendererInput } from "./grid-renderer-input-builder";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import type { CellReadContext, CellReadModel } from "./spreadsheet-ui-session";
import type {
  GridFrameFillPreview,
  GridRendererInput,
  GridWindowModel,
  TableResizePreview,
} from "./spreadsheet-ui-renderer";
import { useGridRendererState } from "./use-grid-renderer-state";

export interface UseGridRendererInputOptions {
  fillPreview: GridFrameFillPreview | null;
  freeze: FreezePaneMetrics;
  gridWindow: GridWindowModel;
  layout: GridLayoutMetrics;
  tableResizePreview: TableResizePreview | null;
}

export function useGridRendererInput({
  fillPreview,
  freeze,
  gridWindow,
  layout,
  tableResizePreview,
}: UseGridRendererInputOptions): GridRendererInput<CellReadModel, CellReadContext> {
  const rendererState = useGridRendererState();

  return useMemo(
    () => createGridRendererInput({
      ...rendererState,
      fillPreview,
      freeze,
      gridWindow,
      layout,
      tableResizePreview,
    }),
    [
      fillPreview,
      freeze,
      gridWindow.renderTransaction,
      gridWindow.visibleWindow,
      layout,
      rendererState,
      tableResizePreview,
    ],
  );
}
