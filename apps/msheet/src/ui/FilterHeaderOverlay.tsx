import { memo, useCallback } from "react";
import { FilterHeaderMenu } from "./FilterHeaderMenu";
import type { FilterHeaderMenuModel } from "./spreadsheet-ui-session";
import { useUiStrings } from "./ui-i18n";
import { FilterHeaderOverlayButtons } from "./filter-header-overlay-buttons";
import type { FilterHeaderOverlayColumn } from "./filter-header-overlay-columns";
import type {
  FilterHeaderMenuActions,
  FilterHeaderMenuState,
} from "./filter-header-overlay-model-derived";

export interface FilterHeaderOverlayProps {
  activeMenuTargetKey: string | null;
  buttons: FilterHeaderOverlayColumn[];
  closeMenu: () => void;
  filterMenuActions: FilterHeaderMenuActions;
  menu: FilterHeaderMenuState | null;
  menuModel: FilterHeaderMenuModel | null;
  returnFocusToMenuTrigger: () => void;
  toggleMenuForColumn: (
    entry: FilterHeaderOverlayColumn,
    trigger: HTMLButtonElement,
  ) => void;
}

export const FilterHeaderOverlay = memo(function FilterHeaderOverlay({
  activeMenuTargetKey,
  buttons,
  closeMenu,
  filterMenuActions,
  menu,
  menuModel,
  returnFocusToMenuTrigger,
  toggleMenuForColumn,
}: FilterHeaderOverlayProps) {
  const { t } = useUiStrings();

  const getColumnButtonLabel = useCallback((headerLabel: string) => (
    t("filterMenu.columnButton", { label: headerLabel })
  ), [t]);

  if (buttons.length === 0) {
    return null;
  }

  return (
    <>
      <FilterHeaderOverlayButtons
        activeMenuCol={menu?.col ?? null}
        activeMenuTargetKey={activeMenuTargetKey}
        columns={buttons}
        getColumnButtonLabel={getColumnButtonLabel}
        onToggleMenu={toggleMenuForColumn}
      />
      {menu && menuModel ? (
        <FilterHeaderMenu
          key={`${activeMenuTargetKey}:${menu.col}`}
          x={menu.x}
          y={menu.y}
          columnLabel={menu.columnLabel}
          options={menuModel.options}
          sortColorOptions={menuModel.sortColorOptions}
          filterColorOptions={menuModel.filterColorOptions}
          draft={menuModel.draft}
          columnValueType={menuModel.columnValueType}
          activeCriterion={menuModel.activeCriterion}
          activeSort={menuModel.activeSort}
          {...filterMenuActions}
          onClose={closeMenu}
          onReturnFocus={returnFocusToMenuTrigger}
        />
      ) : null}
    </>
  );
});
