import { useMemo } from "react";
import { gridRendererSession } from "../store/grid-renderer-session";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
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

export interface UseGridRendererInputOptions {
  fillPreview: GridFrameFillPreview | null;
  gridWindow: GridWindowModel;
  layout: GridLayoutMetrics;
  tableResizePreview: TableResizePreview | null;
}

export function useGridRendererInput({
  fillPreview,
  gridWindow,
  layout,
  tableResizePreview,
}: UseGridRendererInputOptions): AppGridRendererInput {
  const rendererStoreState = useSpreadsheetStore();

  return useMemo(
    () => createGridRendererInputFromSession(gridRendererSession, {
      fillPreview,
      gridWindow,
      layout,
      tableResizePreview,
    }),
    [
      fillPreview,
      gridWindow.renderTransaction,
      gridWindow.visibleWindow,
      layout,
      rendererStoreState,
      tableResizePreview,
    ],
  );
}
