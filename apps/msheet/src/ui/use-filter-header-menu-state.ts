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

interface UseFilterHeaderMenuStateOptions {
  activeButton: FilterHeaderOverlayColumn | null;
  buttons: readonly FilterHeaderOverlayColumn[];
}

export function useFilterHeaderMenuState({
  activeButton,
  buttons,
}: UseFilterHeaderMenuStateOptions) {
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

  useLayoutEffect(() => {
    setMenu((current) => {
      if (!current) return null;
      const currentTargetKey = getFilterHeaderTargetKey(current.target);
      if (
        activeButton?.targetKey === currentTargetKey
        && activeButton.col === current.col
      ) {
        return current;
      }
      const currentButton = buttons.find((button) =>
        button.targetKey === currentTargetKey && button.col === current.col
      );
      return currentButton ? current : null;
    });
  }, [activeButton, buttons]);

  const closeMenu = useCallback(() => {
    setActiveFilterHeaderMenuSource(null);
    setMenu(null);
  }, []);

  const toggleMenuForColumn = useCallback((
    entry: FilterHeaderOverlayColumn,
    trigger: HTMLButtonElement,
  ) => {
    const rect = trigger.getBoundingClientRect();
    const next = menu?.col === entry.col
      && getFilterHeaderTargetKey(menu.target) === entry.targetKey
      ? null
      : {
          target: entry.target,
          col: entry.col,
          x: rect.left,
          y: rect.bottom + 4,
          columnLabel: entry.headerLabel,
          trigger,
        };
    setActiveFilterHeaderMenuSource(next
      ? {
          col: next.col,
          target: next.target,
        }
      : null);
    setMenu(next);
  }, [menu]);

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
    toggleMenuForColumn,
  };
}
