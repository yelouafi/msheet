import { useCallback, useMemo } from "react";
import type {
  FilterCellDisplayResolver,
  WorksheetColorTarget,
  WorksheetFilterCriterion,
} from "./spreadsheet-ui-session";
import { useFilterHeaderCommandStoreBridge } from "./use-filter-header-command-store-bridge";
import { useFilterHeaderModelStoreBridge } from "./use-filter-header-model-store-bridge";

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
  const {
    filterHeaderRenderKey,
    filterMenuDataKey,
    filterMenuSettingsKey,
    getFilterHeaderMenuModel,
    getFilterHeaderModel,
  } = useFilterHeaderModelStoreBridge();
  const {
    clearFilterColumn,
    setFilterColumnCriterion,
    sortFilterRangeByColor,
    sortFilterRangeByColumn,
  } = useFilterHeaderCommandStoreBridge();
  const menuColumn = menu?.col ?? null;

  const filterHeaderModel = useMemo(
    () => getFilterHeaderModel(
      colStart,
      colEnd,
      resolveDisplayText,
    ),
    [
      colEnd,
      colStart,
      filterHeaderRenderKey,
      getFilterHeaderModel,
      resolveDisplayText,
    ],
  );

  const menuModel = useMemo(
    () => menuColumn !== null
      ? getFilterHeaderMenuModel(
          menuColumn,
          resolveDisplayText,
          blanksLabel,
        )
      : null,
    [
      blanksLabel,
      filterMenuDataKey,
      filterMenuSettingsKey,
      getFilterHeaderMenuModel,
      menuColumn,
      resolveDisplayText,
    ],
  );

  const sortAscending = useCallback(() => (
    menuColumn !== null
      ? sortFilterRangeByColumn(menuColumn, "asc")
      : false
  ), [menuColumn, sortFilterRangeByColumn]);

  const sortDescending = useCallback(() => (
    menuColumn !== null
      ? sortFilterRangeByColumn(menuColumn, "desc")
      : false
  ), [menuColumn, sortFilterRangeByColumn]);

  const sortByColor = useCallback((target: WorksheetColorTarget, color?: string) => (
    menuColumn !== null
      ? sortFilterRangeByColor(menuColumn, target, color)
      : false
  ), [menuColumn, sortFilterRangeByColor]);

  const applyCriterion = useCallback((criterion: WorksheetFilterCriterion | null) => {
    if (menuColumn === null) return;

    if (criterion) {
      setFilterColumnCriterion(menuColumn, criterion);
      return;
    }

    clearFilterColumn(menuColumn);
  }, [clearFilterColumn, menuColumn, setFilterColumnCriterion]);

  const clearFilter = useCallback(() => {
    if (menuColumn === null) return;
    clearFilterColumn(menuColumn);
  }, [clearFilterColumn, menuColumn]);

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
