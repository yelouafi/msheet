import type {
  FilterHeaderMenuModel,
  WorksheetFilterSort,
  WorksheetFilterTarget,
} from "./spreadsheet-ui-session";
import type {
  GridRendererRuntimeModel,
} from "./spreadsheet-ui-renderer";
import { useFilterHeaderMenuState } from "./use-filter-header-menu-state";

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
      model: sheetOverlayModel.tableTotalRowPicker,
    },
  };
}
