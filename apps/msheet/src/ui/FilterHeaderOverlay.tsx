import { memo, useCallback } from "react";
import type { RefObject } from "react";
import { FilterHeaderMenu } from "./FilterHeaderMenu";
import type {
  FilterHeaderMenuModel,
} from "./spreadsheet-ui-session";
import { useUiStrings } from "./ui-i18n";
import { FilterHeaderOverlayButtons } from "./filter-header-overlay-buttons";
import type {
  GridRendererRuntimeModel,
} from "./spreadsheet-ui-renderer";
import type {
  WorksheetFilterSort,
  WorksheetFilterTarget,
} from "./spreadsheet-ui-session";

type FilterHeaderOverlayModel = GridRendererRuntimeModel<
  WorksheetFilterTarget,
  WorksheetFilterSort,
  FilterHeaderMenuModel
>["sheetOverlayModel"]["filterHeader"];

export interface FilterHeaderOverlayProps {
  model: FilterHeaderOverlayModel;
  overlayHostRef: RefObject<HTMLDivElement | null>;
  returnFocusToMenuTrigger: () => void;
}

export const FilterHeaderOverlay = memo(function FilterHeaderOverlay({
  model,
  overlayHostRef,
  returnFocusToMenuTrigger,
}: FilterHeaderOverlayProps) {
  const { t } = useUiStrings();
  const {
    activeMenuAnchor,
    buttons,
    commands,
    menu,
  } = model;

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
        onToggleMenu={commands.toggleMenuForButton}
      />
      {activeMenuAnchor && menu ? (
        <FilterHeaderMenu
          key={activeMenuAnchor.id}
          anchor={activeMenuAnchor}
          overlayHostRef={overlayHostRef}
          columnLabel={activeMenuAnchor.button.headerLabel}
          options={menu.options}
          sortColorOptions={menu.sortColorOptions}
          filterColorOptions={menu.filterColorOptions}
          draft={menu.draft}
          columnValueType={menu.columnValueType}
          activeCriterion={menu.activeCriterion}
          activeSort={menu.activeSort}
          commands={menu.commands}
          onDispatchCommand={commands.dispatchCommand}
          onClose={commands.closeMenu}
          onReturnFocus={returnFocusToMenuTrigger}
        />
      ) : null}
    </>
  );
});
