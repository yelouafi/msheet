import { useMemo } from "react";
import type { FreezePaneMetrics } from "./freeze-pane-layout";
import { createGridRendererCellSource } from "./grid-renderer-cell-source";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import type { CellReadContext, CellReadModel } from "./spreadsheet-ui-session";
import {
  createGridRendererInput,
  type GridFrameFillPreview,
  type GridRendererInput,
  type GridWindowModel,
  type TableResizePreview,
} from "./spreadsheet-ui-renderer";
import { useGridRendererBaseInput } from "./use-grid-renderer-base-input";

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
  const rendererBaseInput = useGridRendererBaseInput();

  return useMemo(
    () => createGridRendererInput({
      ...rendererBaseInput,
      cells: {
        cellSource: createGridRendererCellSource(layout, rendererBaseInput.cells),
      },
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
      rendererBaseInput,
      tableResizePreview,
    ],
  );
}
