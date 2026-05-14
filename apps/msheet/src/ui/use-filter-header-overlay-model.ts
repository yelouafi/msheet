import { useMemo } from "react";
import { useFilterHeaderCommandStoreBridge } from "./use-filter-header-command-store-bridge";
import {
  createFilterHeaderMenuActions,
  getFilterHeaderMenuColumn,
  getFilterHeaderMenuTarget,
  type FilterHeaderMenuState,
} from "./filter-header-overlay-model-derived";

interface UseFilterHeaderOverlayModelOptions {
  menu: FilterHeaderMenuState | null;
}

export function useFilterHeaderOverlayModel({
  menu,
}: UseFilterHeaderOverlayModelOptions) {
  const {
    clearFilterTargetColumn,
    setFilterTargetColumnCriterion,
    sortFilterTargetByColor,
    sortFilterTargetByColumn,
  } = useFilterHeaderCommandStoreBridge();
  const menuColumn = getFilterHeaderMenuColumn(menu);
  const menuTarget = getFilterHeaderMenuTarget(menu);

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
    filterMenuActions,
  };
}
