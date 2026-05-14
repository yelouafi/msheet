import type {
  FilterCellDisplayResolver,
} from "./spreadsheet-ui-session";
import {
  getFilterHeaderTargetKey,
} from "./filter-header-overlay-columns";
import { useFilterHeaderMenuState } from "./use-filter-header-menu-state";
import { useFilterHeaderOverlayModel } from "./use-filter-header-overlay-model";
import { useTableTotalRowOverlayStoreBridge } from "./use-table-total-row-overlay-store-bridge";
import { useUiStrings } from "./ui-i18n";

interface UseGridSheetOverlayModelOptions {
  resolveDisplayText: FilterCellDisplayResolver;
}

export function useGridSheetOverlayModel({
  resolveDisplayText,
}: UseGridSheetOverlayModelOptions) {
  const { t } = useUiStrings();
  const {
    closeMenu,
    menu,
    returnFocusToMenuTrigger,
    syncFilterMenuToButtons,
    toggleMenuForColumn,
  } = useFilterHeaderMenuState();
  const {
    menuModel,
    filterMenuActions,
  } = useFilterHeaderOverlayModel({
    resolveDisplayText,
    blanksLabel: t("filterMenu.blanks"),
    menu,
  });
  const {
    setTableColumnTotal,
  } = useTableTotalRowOverlayStoreBridge();

  return {
    syncFilterMenuToButtons,
    filterHeader: {
      activeMenuTargetKey: menu ? getFilterHeaderTargetKey(menu.target) : null,
      closeMenu,
      filterMenuActions,
      menu,
      menuModel,
      returnFocusToMenuTrigger,
      toggleMenuForColumn,
    },
    tableTotalRow: {
      setTableColumnTotal,
    },
  };
}
