import { useCallback, useMemo } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import type {
  FilterCellDisplayResolver,
  WorksheetFilterTarget,
} from "./spreadsheet-ui-session";

export function useFilterHeaderModelStoreBridge() {
  const filterHeaderRenderKey = useSpreadsheetStore((state) => {
    const sheet = state.sheets[state.activeSheetId];
    return JSON.stringify({
      activeSheetId: state.activeSheetId,
      cells: sheet?.cells ?? {},
      filters: sheet?.filters ?? null,
      tables: Object.values(state.tables).filter((table) => table.sheetId === state.activeSheetId),
    });
  });
  const filterMenuDataKey = useSpreadsheetStore((state) => {
    const sheet = state.sheets[state.activeSheetId];
    return JSON.stringify({
      activeSheetId: state.activeSheetId,
      cells: sheet?.cells ?? {},
      filterCriteria: sheet?.filters?.criteria ?? null,
      filterRange: sheet?.filters?.range ?? null,
      filterSort: sheet?.filters?.sort ?? null,
      tables: Object.values(state.tables).filter((table) => table.sheetId === state.activeSheetId),
    });
  });
  const filterMenuSettingsKey = useSpreadsheetStore((s) => [
    s.locale,
    s.dateOrderPreference,
    s.decimalSeparator,
    s.thousandsSeparator,
  ].join("|"));

  const getFilterHeaderModel = useCallback((
    visibleColStart: number,
    visibleColEnd: number,
    resolveDisplayText: FilterCellDisplayResolver,
  ) => (
    useSpreadsheetStore.getState().getFilterHeaderModel(
      visibleColStart,
      visibleColEnd,
      resolveDisplayText,
    )
  ), []);

  const getFilterHeaderModels = useCallback((
    visibleColStart: number,
    visibleColEnd: number,
    resolveDisplayText: FilterCellDisplayResolver,
  ) => (
    useSpreadsheetStore.getState().getFilterHeaderModels(
      visibleColStart,
      visibleColEnd,
      resolveDisplayText,
    )
  ), []);

  const getFilterHeaderMenuModel = useCallback((
    target: WorksheetFilterTarget,
    col: number,
    resolveDisplayText: FilterCellDisplayResolver,
    blanksLabel: string,
  ) => (
    useSpreadsheetStore.getState().getFilterHeaderMenuModel(
      target,
      col,
      resolveDisplayText,
      blanksLabel,
    )
  ), []);

  return useMemo(() => ({
    filterHeaderRenderKey,
    filterMenuDataKey,
    filterMenuSettingsKey,
    getFilterHeaderMenuModel,
    getFilterHeaderModel,
    getFilterHeaderModels,
  }), [
    filterHeaderRenderKey,
    filterMenuDataKey,
    filterMenuSettingsKey,
    getFilterHeaderMenuModel,
    getFilterHeaderModel,
    getFilterHeaderModels,
  ]);
}
