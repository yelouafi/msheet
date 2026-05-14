import {
  getFilterHeaderTargetKey,
} from "./filter-header-overlay-columns";
import { useFilterHeaderMenuCommandDispatcher } from "./use-filter-header-menu-command-dispatcher";
import { useFilterHeaderMenuState } from "./use-filter-header-menu-state";
import { useTableTotalRowCommandDispatcher } from "./use-table-total-row-command-dispatcher";

export function useGridSheetOverlayModel() {
  const {
    closeMenu,
    menu,
    returnFocusToMenuTrigger,
    syncFilterMenuToButtons,
    toggleMenuForColumn,
  } = useFilterHeaderMenuState();
  const dispatchFilterHeaderMenuCommand = useFilterHeaderMenuCommandDispatcher();
  const dispatchTableTotalRowCommand = useTableTotalRowCommandDispatcher();

  return {
    syncFilterMenuToButtons,
    filterHeader: {
      activeMenuTargetKey: menu ? getFilterHeaderTargetKey(menu.target) : null,
      closeMenu,
      dispatchFilterHeaderMenuCommand,
      menu,
      returnFocusToMenuTrigger,
      toggleMenuForColumn,
    },
    tableTotalRow: {
      dispatchTableTotalRowCommand,
    },
  };
}
