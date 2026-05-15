import { useCallback, useLayoutEffect, useRef, useState } from "react";
import {
  getFilterHeaderTargetKey,
  type FilterHeaderOverlayColumn,
} from "./filter-header-overlay-columns";
import type { WorksheetFilterTarget } from "./spreadsheet-ui-session";
import type {
  GridFilterHeaderMenuCommandModel,
} from "./spreadsheet-ui-renderer";

export interface FilterHeaderMenuState {
  target: WorksheetFilterTarget;
  col: number;
  trigger: HTMLButtonElement | null;
}

interface UseFilterHeaderMenuStateOptions {
  activeButton: FilterHeaderOverlayColumn | null;
  buttons: readonly FilterHeaderOverlayColumn[];
  commands: GridFilterHeaderMenuCommandModel;
}

export function useFilterHeaderMenuState({
  activeButton,
  buttons,
  commands,
}: UseFilterHeaderMenuStateOptions) {
  const [menu, setMenu] = useState<FilterHeaderMenuState | null>(null);
  const commandsRef = useRef(commands);

  useLayoutEffect(() => {
    commandsRef.current = commands;
  }, [commands]);

  useLayoutEffect(() => (
    () => commandsRef.current.closeMenu()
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
      if (currentButton) return current;

      commands.closeMenu();
      return null;
    });
  }, [activeButton, buttons, commands]);

  const closeMenu = useCallback(() => {
    commands.closeMenu();
    setMenu(null);
  }, [commands]);

  const toggleMenuForColumn = useCallback((
    entry: FilterHeaderOverlayColumn,
    trigger: HTMLButtonElement,
  ) => {
    const next = menu?.col === entry.col
      && getFilterHeaderTargetKey(menu.target) === entry.targetKey
      ? null
      : {
          target: entry.target,
          col: entry.col,
          trigger,
        };
    if (next) {
      commands.openMenuForButton(entry);
    } else {
      commands.closeMenu();
    }
    setMenu(next);
  }, [commands, menu]);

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
