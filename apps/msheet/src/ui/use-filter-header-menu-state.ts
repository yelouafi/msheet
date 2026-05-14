import { useCallback, useLayoutEffect, useState } from "react";
import { setActiveFilterHeaderMenuSource } from "../store/filter-header-menu-source";
import {
  getFilterHeaderTargetKey,
  type FilterHeaderOverlayColumn,
} from "./filter-header-overlay-columns";
import type { WorksheetFilterTarget } from "./spreadsheet-ui-session";

export interface FilterHeaderMenuState {
  target: WorksheetFilterTarget;
  col: number;
  x: number;
  y: number;
  columnLabel: string;
  trigger: HTMLButtonElement | null;
}

export function useFilterHeaderMenuState() {
  const [menu, setMenu] = useState<FilterHeaderMenuState | null>(null);

  useLayoutEffect(() => {
    setActiveFilterHeaderMenuSource(menu
      ? {
          col: menu.col,
          target: menu.target,
        }
      : null);
  }, [menu]);

  useLayoutEffect(() => (
    () => setActiveFilterHeaderMenuSource(null)
  ), []);

  const syncFilterMenuToButtons = useCallback((buttons: readonly FilterHeaderOverlayColumn[]) => {
    setMenu((current) => {
      if (!current) return null;
      const currentTargetKey = getFilterHeaderTargetKey(current.target);
      const currentButton = buttons.find((button) =>
        button.targetKey === currentTargetKey && button.col === current.col
      );
      return currentButton ? current : null;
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
    syncFilterMenuToButtons,
    toggleMenuForColumn,
  };
}
