import { memo, useCallback, useEffect, useMemo } from "react";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import { FilterHeaderMenu } from "./FilterHeaderMenu";
import type { FilterCellDisplayResolver } from "./spreadsheet-ui-session";
import type { GridWindowModel } from "./spreadsheet-ui-renderer";
import { useUiStrings } from "./ui-i18n";
import { useFilterHeaderOverlayModel } from "./use-filter-header-overlay-model";
import { FilterHeaderOverlayButtons } from "./filter-header-overlay-buttons";
import {
  getFilterHeaderOverlayColumns,
  getFilterHeaderTargetKey,
} from "./filter-header-overlay-columns";
import { useFilterHeaderMenuState } from "./use-filter-header-menu-state";

interface FilterHeaderOverlayProps {
  gridWindow: GridWindowModel;
  layout: GridLayoutMetrics;
  resolveDisplayText: FilterCellDisplayResolver;
}

export const FilterHeaderOverlay = memo(function FilterHeaderOverlay({
  gridWindow,
  layout,
  resolveDisplayText,
}: FilterHeaderOverlayProps) {
  const { renderTransaction, visibleWindow } = gridWindow;
  const { t } = useUiStrings();
  const blanksLabel = t("filterMenu.blanks");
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
    blanksLabel,
    menu,
  });
  const activeMenuTargetKey = menu ? getFilterHeaderTargetKey(menu.target) : null;

  useEffect(() => {
    syncMenuToFilterBounds(filterHeaderModels);
  }, [filterHeaderModels, syncMenuToFilterBounds]);

  const filterColumns = useMemo(() => {
    return getFilterHeaderOverlayColumns(filterHeaderModels, gridWindow, layout);
  }, [filterHeaderModels, gridWindow, layout]);

  const getColumnButtonLabel = useCallback((headerLabel: string) => (
    t("filterMenu.columnButton", { label: headerLabel })
  ), [t]);

  if (filterHeaderModels.length === 0) {
    return null;
  }

  return (
    <>
      <FilterHeaderOverlayButtons
        activeMenuCol={menu?.col ?? null}
        activeMenuTargetKey={activeMenuTargetKey}
        columns={filterColumns}
        getColumnButtonLabel={getColumnButtonLabel}
        renderTransaction={renderTransaction}
        onToggleMenu={toggleMenuForColumn}
      />
      {menu ? (
        <FilterHeaderMenu
          key={`${activeMenuTargetKey}:${menu.col}`}
          x={menu.x}
          y={menu.y}
          columnLabel={menu.columnLabel}
          options={menuModel?.options ?? []}
          sortColorOptions={menuModel?.sortColorOptions ?? []}
          filterColorOptions={menuModel?.filterColorOptions ?? []}
          columnValueType={menuModel?.columnValueType ?? "text"}
          activeCriterion={menuModel?.activeCriterion}
          activeSort={menuModel?.activeSort}
          {...filterMenuActions}
          onClose={closeMenu}
          onReturnFocus={returnFocusToMenuTrigger}
        />
      ) : null}
    </>
  );
});
