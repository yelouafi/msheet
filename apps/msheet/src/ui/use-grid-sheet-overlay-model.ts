import {
  getFilterHeaderTargetKey,
} from "./filter-header-overlay-columns";
import { useFilterHeaderMenuCommandDispatcher } from "./use-filter-header-menu-command-dispatcher";
import { useFilterHeaderMenuState } from "./use-filter-header-menu-state";
import { useTableTotalRowCommandDispatcher } from "./use-table-total-row-command-dispatcher";
import type { AppGridRendererFilterHeaderMenuInput } from "./use-grid-renderer-input";
import { useUiStrings } from "./ui-i18n";

export function useGridSheetOverlayModel() {
  const { t } = useUiStrings();
  const {
    closeMenu,
    menu,
    returnFocusToMenuTrigger,
    syncFilterMenuToButtons,
    toggleMenuForColumn,
  } = useFilterHeaderMenuState();
  const dispatchFilterHeaderMenuCommand = useFilterHeaderMenuCommandDispatcher();
  const dispatchTableTotalRowCommand = useTableTotalRowCommandDispatcher();
  const filterHeaderMenu: AppGridRendererFilterHeaderMenuInput | null = menu
    ? {
        blanksLabel: t("filterMenu.blanks"),
        col: menu.col,
        target: menu.target,
      }
    : null;

  return {
    filterHeaderMenu,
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
