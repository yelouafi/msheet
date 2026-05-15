import type {
  FilterHeaderMenuModel,
  WorksheetFilterSort,
  WorksheetFilterTarget,
} from "./spreadsheet-ui-session";
import type {
  GridRendererRuntimeModel,
} from "./spreadsheet-ui-renderer";
import { useFilterHeaderMenuCommandDispatcher } from "./use-filter-header-menu-command-dispatcher";
import { useFilterHeaderMenuState } from "./use-filter-header-menu-state";
import { useTableTotalRowCommandDispatcher } from "./use-table-total-row-command-dispatcher";

type AppGridSheetOverlayModel = GridRendererRuntimeModel<
  WorksheetFilterTarget,
  WorksheetFilterSort,
  FilterHeaderMenuModel
>["sheetOverlayModel"];

export function useGridSheetOverlayModel(
  sheetOverlayModel: AppGridSheetOverlayModel,
) {
  const {
    closeMenu,
    menu,
    returnFocusToMenuTrigger,
    toggleMenuForColumn,
  } = useFilterHeaderMenuState({
    activeButton: sheetOverlayModel.activeFilterHeaderButton,
    buttons: sheetOverlayModel.filterHeaderButtons,
    commands: sheetOverlayModel.filterHeaderMenuCommands,
  });
  const dispatchFilterHeaderMenuCommand = useFilterHeaderMenuCommandDispatcher();
  const dispatchTableTotalRowCommand = useTableTotalRowCommandDispatcher();

  return {
    filterHeader: {
      activeMenuAnchor: menu
        ? sheetOverlayModel.activeFilterHeaderMenuAnchor
        : null,
      buttons: sheetOverlayModel.filterHeaderButtons,
      closeMenu,
      dispatchFilterHeaderMenuCommand,
      menu,
      menuModel: sheetOverlayModel.filterHeaderMenu,
      returnFocusToMenuTrigger,
      toggleMenuForColumn,
    },
    tableTotalRow: {
      dispatchTableTotalRowCommand,
      model: sheetOverlayModel.tableTotalRowPicker,
    },
  };
}
