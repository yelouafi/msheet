import {
  memo,
  useCallback,
  useLayoutEffect,
  useMemo,
  useRef,
} from "react";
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
}

export const FilterHeaderOverlay = memo(function FilterHeaderOverlay({
  model,
  overlayHostRef,
}: FilterHeaderOverlayProps) {
  const { t } = useUiStrings();
  const {
    activeMenuAnchor,
    buttons,
    commands,
    menu,
  } = model;
  const commandsRef = useRef(commands);

  useLayoutEffect(() => {
    commandsRef.current = commands;
  }, [commands]);

  useLayoutEffect(() => (
    () => commandsRef.current.closeMenu()
  ), []);

  useLayoutEffect(() => {
    if (activeMenuAnchor || !menu) return;

    commands.closeMenu();
  }, [
    activeMenuAnchor,
    commands,
    menu,
  ]);

  const getColumnButtonLabel = useCallback((headerLabel: string) => (
    t("filterMenu.columnButton", { label: headerLabel })
  ), [t]);
  const blankOptionLabel = t("filterMenu.blanks");
  const localizedMenuOptions = useMemo(() => (
    menu?.options.map((option) => {
      if (option.criterion.type !== "blank") return option;
      if (option.label === blankOptionLabel) return option;
      return {
        ...option,
        label: blankOptionLabel,
      };
    }) ?? []
  ), [blankOptionLabel, menu?.options]);
  const returnFocusToMenuTrigger = useCallback(() => {
    const button = activeMenuAnchor?.button;
    if (typeof document === "undefined" || !button) return;

    document
      .querySelector<HTMLButtonElement>(
        `[data-testid="filter-header-button-${button.col}"][data-filter-target="${button.targetKey}"]`,
      )
      ?.focus();
  }, [activeMenuAnchor]);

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
          options={localizedMenuOptions}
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
