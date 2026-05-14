import { useEffect, useMemo } from "react";
import { createGridSheetOverlayViewModel } from "./spreadsheet-ui-renderer";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import type { GridWindowModel } from "./spreadsheet-ui-renderer";
import type {
  FilterCellDisplayResolver,
  SpreadsheetTable,
  SpreadsheetTableTotalFunction,
  WorksheetFilterSort,
  WorksheetFilterTarget,
} from "./spreadsheet-ui-session";
import {
  getFilterHeaderOverlaySources,
  getFilterHeaderTargetKey,
} from "./filter-header-overlay-columns";
import { useFilterHeaderMenuState } from "./use-filter-header-menu-state";
import { useFilterHeaderOverlayModel } from "./use-filter-header-overlay-model";
import { useTableTotalRowOverlayStoreBridge } from "./use-table-total-row-overlay-store-bridge";
import { useUiStrings } from "./ui-i18n";

interface UseGridSheetOverlayModelOptions {
  gridWindow: GridWindowModel;
  layout: GridLayoutMetrics;
  resolveDisplayText: FilterCellDisplayResolver;
}

export function useGridSheetOverlayModel({
  gridWindow,
  layout,
  resolveDisplayText,
}: UseGridSheetOverlayModelOptions) {
  const { renderTransaction, visibleWindow } = gridWindow;
  const { t } = useUiStrings();
  const {
    closeMenu,
    menu,
    returnFocusToMenuTrigger,
    syncMenuToFilterBounds,
    toggleMenuForColumn,
  } = useFilterHeaderMenuState();
  const {
    filterHeaderModels,
    menuModel,
    filterMenuActions,
  } = useFilterHeaderOverlayModel({
    colStart: renderTransaction.freeze.frozenColumns > 0 ? 0 : visibleWindow.colStart,
    colEnd: visibleWindow.colEnd,
    resolveDisplayText,
    blanksLabel: t("filterMenu.blanks"),
    menu,
  });
  const {
    activeCell,
    activeSheetId,
    editingCell,
    setTableColumnTotal,
    tables,
  } = useTableTotalRowOverlayStoreBridge();

  useEffect(() => {
    syncMenuToFilterBounds(filterHeaderModels);
  }, [filterHeaderModels, syncMenuToFilterBounds]);

  const filterHeaderSources = useMemo(
    () => getFilterHeaderOverlaySources(filterHeaderModels),
    [filterHeaderModels],
  );

  const model = useMemo(
    () => createGridSheetOverlayViewModel<
      WorksheetFilterTarget,
      WorksheetFilterSort,
      SpreadsheetTable,
      SpreadsheetTableTotalFunction
    >({
      filterHeaderSources,
      layout,
      renderTransaction,
      tableTotalRow: {
        activeCell,
        activeSheetId,
        defaultTotalFunction: "none",
        editingCell,
        tables,
      },
    }),
    [
      activeCell,
      activeSheetId,
      editingCell,
      filterHeaderSources,
      layout,
      renderTransaction,
      tables,
    ],
  );

  return {
    filterHeader: {
      activeMenuTargetKey: menu ? getFilterHeaderTargetKey(menu.target) : null,
      buttons: model.filterHeaderButtons,
      closeMenu,
      filterMenuActions,
      menu,
      menuModel,
      returnFocusToMenuTrigger,
      toggleMenuForColumn,
    },
    tableTotalRow: {
      model: model.tableTotalRowPicker,
      setTableColumnTotal,
    },
  };
}
