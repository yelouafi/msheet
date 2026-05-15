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
  const { filterHeader } = sheetOverlayModel;
  const { commands } = filterHeader;
  const filterHeaderMenuCommandsRef = useRef(commands);

  useLayoutEffect(() => {
    filterHeaderMenuCommandsRef.current = commands;
  }, [commands]);

  useLayoutEffect(() => (
    () => filterHeaderMenuCommandsRef.current.closeMenu()
  ), []);

  useLayoutEffect(() => {
    if (filterHeader.activeMenuAnchor || !filterHeader.menu) {
      return;
    }

    commands.closeMenu();
  }, [
    commands,
    filterHeader.activeMenuAnchor,
    filterHeader.menu,
  ]);

  const returnFocusToMenuTrigger = useCallback(() => {
    const button = filterHeader.activeMenuAnchor?.button;
    if (typeof document === "undefined" || !button) return;

    document
      .querySelector<HTMLButtonElement>(
        `[data-testid="filter-header-button-${button.col}"][data-filter-target="${button.targetKey}"]`,
      )
      ?.focus();
  }, [filterHeader.activeMenuAnchor]);

  return {
    filterHeader: {
      model: filterHeader,
      returnFocusToMenuTrigger,
    },
    tableTotalRow: {
      model: sheetOverlayModel.tableTotalRowPicker,
    },
  };
}
