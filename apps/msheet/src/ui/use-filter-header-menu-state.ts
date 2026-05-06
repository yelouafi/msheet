import { useCallback, useState } from "react";
import type { FilterHeaderModel } from "./spreadsheet-ui-session";
import type { FilterHeaderOverlayColumn } from "./filter-header-overlay-columns";
import type { FilterHeaderMenuState } from "./filter-header-overlay-model-derived";

type FilterHeaderBounds = FilterHeaderModel["bounds"];

export function useFilterHeaderMenuState() {
  const [menu, setMenu] = useState<FilterHeaderMenuState | null>(null);

  const syncMenuToFilterBounds = useCallback((filterBounds: FilterHeaderBounds | null) => {
    setMenu((current) => {
      if (!filterBounds) return null;
      if (
        current
        && (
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
      ? null
      : {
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
      : document.querySelector<HTMLButtonElement>(`[data-testid="filter-header-button-${menu.col}"]`);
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
