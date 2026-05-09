import { memo, useCallback, useEffect, useMemo } from "react";
import type { GridLayoutMetrics, GridWindow } from "./spreadsheet-ui-layout";
import type { GridViewportState } from "./layout/grid-viewport-state";
import type { FreezePaneMetrics } from "./freeze-pane-layout";
import { FilterHeaderMenu } from "./FilterHeaderMenu";
import type { FilterCellDisplayResolver } from "./spreadsheet-ui-session";
import { useUiStrings } from "./ui-i18n";
import { useFilterHeaderOverlayModel } from "./use-filter-header-overlay-model";
import { FilterHeaderOverlayButtons } from "./filter-header-overlay-buttons";
import {
  getFilterHeaderOverlayColumns,
  getFilterHeaderTargetKey,
} from "./filter-header-overlay-columns";
import { useFilterHeaderMenuState } from "./use-filter-header-menu-state";

interface FilterHeaderOverlayProps {
  freeze: FreezePaneMetrics;
  layout: GridLayoutMetrics;
  viewport: GridViewportState;
  visibleWindow: GridWindow;
  resolveDisplayText: FilterCellDisplayResolver;
}

export const FilterHeaderOverlay = memo(function FilterHeaderOverlay({
  freeze,
  layout,
  viewport,
  visibleWindow,
  resolveDisplayText,
}: FilterHeaderOverlayProps) {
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
    colStart: freeze.frozenColumns > 0 ? 0 : visibleWindow.colStart,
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
    return getFilterHeaderOverlayColumns(filterHeaderModels, layout, viewport, freeze);
  }, [filterHeaderModels, freeze, layout, viewport]);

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
