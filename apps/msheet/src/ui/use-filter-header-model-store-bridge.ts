import { useCallback, useMemo } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import type {
  FilterCellDisplayResolver,
  WorksheetFilterTarget,
} from "./spreadsheet-ui-session";

export function useFilterHeaderModelStoreBridge() {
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
    filterMenuDataKey,
    filterMenuSettingsKey,
    getFilterHeaderMenuModel,
  }), [
    filterMenuDataKey,
    filterMenuSettingsKey,
    getFilterHeaderMenuModel,
  ]);
}
