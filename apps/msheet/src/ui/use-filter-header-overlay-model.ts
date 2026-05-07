import { useMemo } from "react";
import type { FilterCellDisplayResolver } from "./spreadsheet-ui-session";
import { useFilterHeaderCommandStoreBridge } from "./use-filter-header-command-store-bridge";
import { useFilterHeaderModelStoreBridge } from "./use-filter-header-model-store-bridge";
import {
  createFilterHeaderMenuActions,
  getFilterHeaderMenuColumn,
  getFilterHeaderMenuTarget,
  getFilterHeaderOverlayHeaderModel,
  getFilterHeaderOverlayMenuModel,
  type FilterHeaderMenuState,
} from "./filter-header-overlay-model-derived";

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
    getFilterHeaderModels,
  } = useFilterHeaderModelStoreBridge();
  const {
    clearFilterTargetColumn,
    setFilterTargetColumnCriterion,
    sortFilterTargetByColor,
    sortFilterTargetByColumn,
  } = useFilterHeaderCommandStoreBridge();
  const menuColumn = getFilterHeaderMenuColumn(menu);
  const menuTarget = getFilterHeaderMenuTarget(menu);

  const filterHeaderModels = useMemo(
    () => getFilterHeaderOverlayHeaderModel({
      colStart,
      colEnd,
      resolveDisplayText,
      getFilterHeaderModels,
    }),
    [
      colEnd,
      colStart,
      filterHeaderRenderKey,
      getFilterHeaderModels,
      resolveDisplayText,
    ],
  );

  const menuModel = useMemo(
    () => getFilterHeaderOverlayMenuModel({
      blanksLabel,
      menuColumn,
      menuTarget,
      resolveDisplayText,
      getFilterHeaderMenuModel,
    }),
    [
      blanksLabel,
      filterMenuDataKey,
      filterMenuSettingsKey,
      getFilterHeaderMenuModel,
      menuColumn,
      menuTarget,
      resolveDisplayText,
    ],
  );

  const filterMenuActions = useMemo(
    () => createFilterHeaderMenuActions({
      menuColumn,
      menuTarget,
      clearFilterTargetColumn,
      setFilterTargetColumnCriterion,
      sortFilterTargetByColor,
      sortFilterTargetByColumn,
    }),
    [
      clearFilterTargetColumn,
      menuColumn,
      menuTarget,
      setFilterTargetColumnCriterion,
      sortFilterTargetByColor,
      sortFilterTargetByColumn,
    ],
  );

  return {
    filterHeaderModels,
    menuModel,
    filterMenuActions,
  };
}
