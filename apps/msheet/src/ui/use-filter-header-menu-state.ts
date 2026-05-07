import { useCallback, useState } from "react";
import type { FilterHeaderModel } from "./spreadsheet-ui-session";
import {
  getFilterHeaderTargetKey,
  type FilterHeaderOverlayColumn,
} from "./filter-header-overlay-columns";
import type { FilterHeaderMenuState } from "./filter-header-overlay-model-derived";

type FilterHeaderBounds = FilterHeaderModel["bounds"];
type FilterHeaderTarget = FilterHeaderModel["target"];

export function useFilterHeaderMenuState() {
  const [menu, setMenu] = useState<FilterHeaderMenuState | null>(null);

  const syncMenuToFilterBounds = useCallback((
    filterBounds: FilterHeaderBounds | null,
    filterTarget: FilterHeaderTarget | null,
  ) => {
    setMenu((current) => {
      if (!filterBounds || !filterTarget) return null;
      if (
        current
        && (
          getFilterHeaderTargetKey(current.target) !== getFilterHeaderTargetKey(filterTarget)
          ||
          current.col < filterBounds.topLeft.col
          || current.col > filterBounds.bottomRight.col
        )
      ) {
        return null;
      }
      return current;
    });
  }, []);

  const closeMenu = useCallback(() => {
    setMenu(null);
  }, []);

  const toggleMenuForColumn = useCallback((
    entry: FilterHeaderOverlayColumn,
    trigger: HTMLButtonElement,
  ) => {
    const rect = trigger.getBoundingClientRect();
    setMenu((current) => current?.col === entry.col
      && getFilterHeaderTargetKey(current.target) === entry.targetKey
      ? null
      : {
          target: entry.target,
          col: entry.col,
          x: rect.left,
          y: rect.bottom + 4,
          columnLabel: entry.headerLabel,
          trigger,
        });
  }, []);

  const returnFocusToMenuTrigger = useCallback(() => {
    const currentTrigger = typeof document === "undefined" || !menu
      ? null
      : document.querySelector<HTMLButtonElement>(
          `[data-testid="filter-header-button-${menu.col}"][data-filter-target="${getFilterHeaderTargetKey(menu.target)}"]`,
        );
    (currentTrigger ?? menu?.trigger)?.focus();
  }, [menu]);

  return {
    closeMenu,
    menu,
    returnFocusToMenuTrigger,
    syncMenuToFilterBounds,
    toggleMenuForColumn,
  };
}
