import {
  useCallback,
  useLayoutEffect,
  useRef,
} from "react";
import type {
  FilterHeaderMenuModel,
  WorksheetFilterSort,
  WorksheetFilterTarget,
} from "./spreadsheet-ui-session";
import type {
  GridRendererRuntimeModel,
} from "./spreadsheet-ui-renderer";

type AppGridSheetOverlayModel = GridRendererRuntimeModel<
  WorksheetFilterTarget,
  WorksheetFilterSort,
  FilterHeaderMenuModel
>["sheetOverlayModel"];

export function useGridSheetOverlayModel(
  sheetOverlayModel: AppGridSheetOverlayModel,
) {
  const {
    activeFilterHeaderMenuAnchor,
    filterHeaderMenuCommands,
  } = sheetOverlayModel;
  const filterHeaderMenuCommandsRef = useRef(filterHeaderMenuCommands);

  useLayoutEffect(() => {
    filterHeaderMenuCommandsRef.current = filterHeaderMenuCommands;
  }, [filterHeaderMenuCommands]);

  useLayoutEffect(() => (
    () => filterHeaderMenuCommandsRef.current.closeMenu()
  ), []);

  useLayoutEffect(() => {
    if (activeFilterHeaderMenuAnchor || !sheetOverlayModel.filterHeaderMenu) {
      return;
    }

    filterHeaderMenuCommands.closeMenu();
  }, [
    activeFilterHeaderMenuAnchor,
    filterHeaderMenuCommands,
    sheetOverlayModel.filterHeaderMenu,
  ]);

  const closeMenu = useCallback(() => {
    filterHeaderMenuCommands.closeMenu();
  }, [filterHeaderMenuCommands]);
  const toggleMenuForColumn = useCallback((
    entry: AppGridSheetOverlayModel["filterHeaderButtons"][number],
  ) => {
    if (activeFilterHeaderMenuAnchor?.button.id === entry.id) {
      filterHeaderMenuCommands.closeMenu();
      return;
    }

    filterHeaderMenuCommands.openMenuForButton(entry);
  }, [
    activeFilterHeaderMenuAnchor,
    filterHeaderMenuCommands,
  ]);
  const returnFocusToMenuTrigger = useCallback(() => {
    const button = activeFilterHeaderMenuAnchor?.button;
    if (typeof document === "undefined" || !button) return;

    document
      .querySelector<HTMLButtonElement>(
        `[data-testid="filter-header-button-${button.col}"][data-filter-target="${button.targetKey}"]`,
      )
      ?.focus();
  }, [activeFilterHeaderMenuAnchor]);

  return {
    filterHeader: {
      activeMenuAnchor: activeFilterHeaderMenuAnchor,
      buttons: sheetOverlayModel.filterHeaderButtons,
      closeMenu,
      dispatchFilterHeaderMenuCommand:
        filterHeaderMenuCommands.dispatchCommand,
      menuModel: sheetOverlayModel.filterHeaderMenu,
      returnFocusToMenuTrigger,
      toggleMenuForColumn,
    },
    tableTotalRow: {
      model: sheetOverlayModel.tableTotalRowPicker,
    },
  };
}
