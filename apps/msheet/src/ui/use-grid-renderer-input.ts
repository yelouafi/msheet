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
import { useUiStrings } from "./ui-i18n";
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
  const { t } = useUiStrings();
  const filterHeaderMenuBlanksLabel = t("filterMenu.blanks");

  return useMemo(
    () => createGridRendererInputFromSession(gridRendererSession, {
      filterHeaderMenuBlanksLabel,
      fillPreview,
      gridWindow,
      layout,
      tableResizePreview,
    }),
    [
      fillPreview,
      filterHeaderMenuBlanksLabel,
      gridWindow.renderTransaction,
      gridWindow.visibleWindow,
      layout,
      rendererStoreState,
      tableResizePreview,
    ],
  );
}
