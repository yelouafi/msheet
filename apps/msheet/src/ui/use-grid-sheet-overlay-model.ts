import type {
  FilterHeaderMenuModel,
  WorksheetFilterSort,
  WorksheetFilterTarget,
} from "./spreadsheet-ui-session";
import type {
  GridRendererRuntimeModel,
} from "./spreadsheet-ui-renderer";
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
  const dispatchTableTotalRowCommand = useTableTotalRowCommandDispatcher();

  return {
    filterHeader: {
      activeMenuAnchor: menu
        ? sheetOverlayModel.activeFilterHeaderMenuAnchor
        : null,
      buttons: sheetOverlayModel.filterHeaderButtons,
      closeMenu,
      dispatchFilterHeaderMenuCommand:
        sheetOverlayModel.filterHeaderMenuCommands.dispatchCommand,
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
