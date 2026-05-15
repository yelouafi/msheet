import { memo, useCallback } from "react";
import type { RefObject } from "react";
import { FilterHeaderMenu } from "./FilterHeaderMenu";
import type {
  FilterHeaderMenuCommand,
  FilterHeaderMenuModel,
} from "./spreadsheet-ui-session";
import { useUiStrings } from "./ui-i18n";
import { FilterHeaderOverlayButtons } from "./filter-header-overlay-buttons";
import type { FilterHeaderOverlayColumn } from "./filter-header-overlay-columns";
import type {
  GridFilterHeaderMenuAnchorViewModel,
} from "./spreadsheet-ui-renderer";
import type { FilterHeaderMenuState } from "./use-filter-header-menu-state";
import type {
  WorksheetFilterSort,
  WorksheetFilterTarget,
} from "./spreadsheet-ui-session";

type FilterHeaderMenuAnchor = GridFilterHeaderMenuAnchorViewModel<
  WorksheetFilterTarget,
  WorksheetFilterSort
>;

export interface FilterHeaderOverlayProps {
  activeMenuAnchor: FilterHeaderMenuAnchor | null;
  buttons: FilterHeaderOverlayColumn[];
  closeMenu: () => void;
  dispatchFilterHeaderMenuCommand: (command: FilterHeaderMenuCommand) => boolean;
  menu: FilterHeaderMenuState | null;
  menuModel: FilterHeaderMenuModel | null;
  overlayHostRef: RefObject<HTMLDivElement | null>;
  returnFocusToMenuTrigger: () => void;
  toggleMenuForColumn: (
    entry: FilterHeaderOverlayColumn,
    trigger: HTMLButtonElement,
  ) => void;
}

export const FilterHeaderOverlay = memo(function FilterHeaderOverlay({
  activeMenuAnchor,
  buttons,
  closeMenu,
  dispatchFilterHeaderMenuCommand,
  menu,
  menuModel,
  overlayHostRef,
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
        activeMenuAnchor={activeMenuAnchor}
        columns={buttons}
        getColumnButtonLabel={getColumnButtonLabel}
        onToggleMenu={toggleMenuForColumn}
      />
      {menu && menuModel && activeMenuAnchor ? (
        <FilterHeaderMenu
          key={activeMenuAnchor.id}
          anchor={activeMenuAnchor}
          overlayHostRef={overlayHostRef}
          columnLabel={activeMenuAnchor.button.headerLabel}
          options={menuModel.options}
          sortColorOptions={menuModel.sortColorOptions}
          filterColorOptions={menuModel.filterColorOptions}
          draft={menuModel.draft}
          columnValueType={menuModel.columnValueType}
          activeCriterion={menuModel.activeCriterion}
          activeSort={menuModel.activeSort}
          commands={menuModel.commands}
          onDispatchCommand={dispatchFilterHeaderMenuCommand}
          onClose={closeMenu}
          onReturnFocus={returnFocusToMenuTrigger}
        />
      ) : null}
    </>
  );
});
