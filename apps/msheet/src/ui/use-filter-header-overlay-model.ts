import { useCallback, useMemo } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import type {
  FilterCellDisplayResolver,
  WorksheetColorTarget,
  WorksheetFilterCriterion,
} from "./spreadsheet-ui-session";

export interface FilterHeaderMenuState {
  col: number;
  x: number;
  y: number;
  columnLabel: string;
  trigger: HTMLButtonElement | null;
}

interface UseFilterHeaderOverlayModelOptions {
  colStart: number;
  colEnd: number;
  resolveDisplayText: FilterCellDisplayResolver;
  blanksLabel: string;
  menu: FilterHeaderMenuState | null;
}

export function useFilterHeaderOverlayModel({
  colStart,
  colEnd,
  resolveDisplayText,
  blanksLabel,
  menu,
}: UseFilterHeaderOverlayModelOptions) {
  const activeSheet = useSpreadsheetStore((s) => s.sheets[s.activeSheetId]);
  const menuColumn = menu?.col ?? null;

  const filterHeaderModel = useMemo(
    () => useSpreadsheetStore.getState().getFilterHeaderModel(
      colStart,
      colEnd,
      resolveDisplayText,
    ),
    [
      activeSheet,
      colEnd,
      colStart,
      resolveDisplayText,
    ],
  );

  const menuModel = useMemo(
    () => menuColumn !== null
      ? useSpreadsheetStore.getState().getFilterHeaderMenuModel(
          menuColumn,
          resolveDisplayText,
          blanksLabel,
        )
      : null,
    [activeSheet, blanksLabel, menuColumn, resolveDisplayText],
  );

  const sortAscending = useCallback(() => (
    menuColumn !== null
      ? useSpreadsheetStore.getState().sortFilterRangeByColumn(menuColumn, "asc")
      : false
  ), [menuColumn]);

  const sortDescending = useCallback(() => (
    menuColumn !== null
      ? useSpreadsheetStore.getState().sortFilterRangeByColumn(menuColumn, "desc")
      : false
  ), [menuColumn]);

  const sortByColor = useCallback((target: WorksheetColorTarget, color?: string) => (
    menuColumn !== null
      ? useSpreadsheetStore.getState().sortFilterRangeByColor(menuColumn, target, color)
      : false
  ), [menuColumn]);

  const applyCriterion = useCallback((criterion: WorksheetFilterCriterion | null) => {
    if (menuColumn === null) return;

    if (criterion) {
      useSpreadsheetStore.getState().setFilterColumnCriterion(menuColumn, criterion);
      return;
    }

    useSpreadsheetStore.getState().clearFilterColumn(menuColumn);
  }, [menuColumn]);

  const clearFilter = useCallback(() => {
    if (menuColumn === null) return;
    useSpreadsheetStore.getState().clearFilterColumn(menuColumn);
  }, [menuColumn]);

  return {
    filterHeaderModel,
    menuModel,
    filterMenuActions: {
      onSortAscending: sortAscending,
      onSortDescending: sortDescending,
      onSortByColor: sortByColor,
      onApplyCriterion: applyCriterion,
      onClearFilter: clearFilter,
    },
  };
}
