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
  type GridRendererInput,
  type GridWindowModel,
} from "./spreadsheet-ui-renderer";

export type AppGridRendererInput = GridRendererInput<
  CellReadModel,
  CellReadContext,
  WorksheetFilterTarget,
  WorksheetFilterSort,
  FilterHeaderMenuModel
>;

export interface UseGridRendererInputOptions {
  gridWindow: GridWindowModel;
  layout: GridLayoutMetrics;
}

export function useGridRendererInput({
  gridWindow,
  layout,
}: UseGridRendererInputOptions): AppGridRendererInput {
  const rendererStoreState = useSpreadsheetStore();

  return useMemo(
    () => createGridRendererInputFromSession(gridRendererSession, {
      gridWindow,
      layout,
    }),
    [
      gridWindow.renderTransaction,
      gridWindow.visibleWindow,
      layout,
      rendererStoreState,
    ],
  );
}
