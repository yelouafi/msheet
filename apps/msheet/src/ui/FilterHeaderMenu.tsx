import {
  useCallback,
  useEffect,
  useState,
  type KeyboardEvent as ReactKeyboardEvent,
  type RefObject,
} from "react";
import type {
  FilterColumnValueType,
  FilterHeaderColorOption,
  FilterHeaderMenuCommand,
  FilterHeaderMenuCommandModel,
  FilterHeaderMenuDraftModel,
  FilterHeaderOption,
  WorksheetFilterCriterion,
  WorksheetFilterSort,
  WorksheetFilterTarget,
} from "./spreadsheet-ui-session";
import type {
  GridFilterHeaderMenuAnchorViewModel,
} from "./spreadsheet-ui-renderer";
import {
  focusMenuElement,
  focusRelativeMenuElement,
  getOwnedMenuFocusableElements,
} from "./menu-keyboard";
import { useFilterHeaderMenuModel } from "./use-filter-header-menu-model";
import { FilterHeaderMenuSortSection } from "./filter-header-menu-sort-section";
import { FilterHeaderMenuFilterSection } from "./filter-header-menu-filter-section";
import {
  FILTER_HEADER_MENU_OWNER_ID,
  FilterHeaderMenuShell,
} from "./filter-header-menu-shell";
import { useFilterHeaderMenuGlobalEvents } from "./use-filter-header-menu-global-events";
import { useFilterHeaderMenuPosition } from "./use-filter-header-menu-position";
import { useFilterHeaderMenuDraft } from "./use-filter-header-menu-draft";
import {
  clickFocusedToggleControl,
  shouldKeepNativeControlKeyHandling,
} from "./filter-header-menu-utils";

interface FilterHeaderMenuProps {
  anchor: GridFilterHeaderMenuAnchorViewModel<
    WorksheetFilterTarget,
    WorksheetFilterSort
  >;
  columnLabel: string;
  options: FilterHeaderOption[];
  sortColorOptions: FilterHeaderColorOption[];
  filterColorOptions: FilterHeaderColorOption[];
  draft: FilterHeaderMenuDraftModel;
  commands: FilterHeaderMenuCommandModel;
  columnValueType: FilterColumnValueType;
  activeCriterion?: WorksheetFilterCriterion;
  activeSort?: WorksheetFilterSort;
  overlayHostRef: RefObject<HTMLElement | null>;
  onDispatchCommand: (command: FilterHeaderMenuCommand) => boolean;
  onClose: () => void;
  onReturnFocus?: () => void;
}

export function FilterHeaderMenu({
  anchor,
  columnLabel,
  options,
  sortColorOptions,
  filterColorOptions,
  draft,
  commands,
  columnValueType,
  activeCriterion,
  activeSort,
  overlayHostRef,
  onDispatchCommand,
  onClose,
  onReturnFocus,
}: FilterHeaderMenuProps) {
  const {
    initialDraftState,
    conditionOperators,
    isConditionReady,
    conditionOperatorNeedsValue,
    getDefaultConditionValueOperator,
    getDefaultSelectedKeys,
    buildCriterion,
    areCriteriaEqual,
  } = useFilterHeaderMenuModel({
    draft,
  });
  const onApplyCriterion = useCallback((criterion: WorksheetFilterCriterion | null) => {
    onDispatchCommand(commands.createApplyCriterionCommand(criterion));
  }, [commands, onDispatchCommand]);
  const onClearFilter = useCallback(() => {
    onDispatchCommand(commands.clearFilter);
  }, [commands.clearFilter, onDispatchCommand]);
  const {
    autoApply,
    canApply,
    canClear,
    deferredSearch,
    filteredOptions,
    firstCondition,
    firstConditionReady,
    search,
    secondCondition,
    selectedFilterColorKey,
    selectedKeys,
    suggestionLabels,
    relation,
    applyDraftCriterion,
    clearDraftCriterion,
    setAutoApply,
    setSearch,
    switchToColorMode,
    toggleAllVisibleOptions,
    toggleValueOption,
    updateCondition,
    updateConditionRelation,
  } = useFilterHeaderMenuDraft({
    activeCriterion,
    initialDraftState,
    options,
    areCriteriaEqual,
    buildCriterion,
    getDefaultSelectedKeys,
    isConditionReady,
    onApplyCriterion,
    onClearFilter,
  });
  const [menuDismissTick, setMenuDismissTick] = useState(0);
  const { position, rootRef } = useFilterHeaderMenuPosition({
    anchor,
    deferredSearch,
    optionsCount: options.length,
    overlayHostRef,
  });

  const closeAndRestoreFocus = useCallback(() => {
    onClose();
    if (!onReturnFocus || typeof window === "undefined") return;

    const schedule = window.requestAnimationFrame
      ?? ((callback: FrameRequestCallback) => window.setTimeout(() => callback(0), 0));
    schedule(() => onReturnFocus());
  }, [onClose, onReturnFocus]);

  const dispatchAndRestoreFocus = useCallback((command: FilterHeaderMenuCommand) => {
    const handled = onDispatchCommand(command);
    if (handled) {
      closeAndRestoreFocus();
    }
    return handled;
  }, [closeAndRestoreFocus, onDispatchCommand]);

  useEffect(() => {
    setMenuDismissTick(0);
  }, [initialDraftState]);

  useFilterHeaderMenuGlobalEvents({
    closeAndRestoreFocus,
    onClose,
  });

  function handleDialogKeyDown(event: ReactKeyboardEvent<HTMLDivElement>) {
    if (event.defaultPrevented) return;

    const target = event.target instanceof HTMLElement ? event.target : null;
    if (event.key === "Enter" && clickFocusedToggleControl(target)) {
      event.preventDefault();
      return;
    }

    if (
      event.key !== "ArrowDown"
      && event.key !== "ArrowUp"
      && event.key !== "Home"
      && event.key !== "End"
    ) {
      return;
    }

    if (shouldKeepNativeControlKeyHandling(target, event.key)) return;

    const focusable = getOwnedMenuFocusableElements(FILTER_HEADER_MENU_OWNER_ID);
    if (focusable.length === 0) return;

    event.preventDefault();
    if (event.key === "Home") {
      focusMenuElement(focusable[0]);
      return;
    }
    if (event.key === "End") {
      focusMenuElement(focusable[focusable.length - 1]);
      return;
    }

    focusRelativeMenuElement(
      focusable,
      document.activeElement instanceof HTMLElement ? document.activeElement : target,
      event.key === "ArrowDown" ? 1 : -1,
    );
  }

  return (
    <FilterHeaderMenuShell
      columnLabel={columnLabel}
      position={position}
      rootRef={rootRef}
      onPointerDownCapture={(event) => {
        if ((event.target as HTMLElement | null)?.closest(`[data-menu-portal-owned-by="${FILTER_HEADER_MENU_OWNER_ID}"]`)) {
          return;
        }
        setMenuDismissTick((current) => current + 1);
      }}
      onKeyDown={handleDialogKeyDown}
    >
      <FilterHeaderMenuSortSection
        ownerId={FILTER_HEADER_MENU_OWNER_ID}
        menuDismissTick={menuDismissTick}
        sortColorOptions={sortColorOptions}
        activeSort={activeSort}
        onSortAscending={() => dispatchAndRestoreFocus(commands.sortAscending)}
        onSortDescending={() => dispatchAndRestoreFocus(commands.sortDescending)}
        onSortByColor={(target, color) => (
          dispatchAndRestoreFocus(commands.createSortByColorCommand(target, color))
        )}
      />

      <div className="my-3 h-px bg-gray-200" />

      <FilterHeaderMenuFilterSection
        activeCriterion={activeCriterion}
        autoApply={autoApply}
        canApply={canApply}
        canClear={canClear}
        columnLabel={columnLabel}
        columnValueType={columnValueType}
        conditionOperators={conditionOperators}
        filterColorOptions={filterColorOptions}
        filteredOptions={filteredOptions}
        firstCondition={firstCondition}
        firstConditionReady={firstConditionReady}
        menuDismissTick={menuDismissTick}
        optionsCount={options.length}
        ownerId={FILTER_HEADER_MENU_OWNER_ID}
        relation={relation}
        search={search}
        secondCondition={secondCondition}
        selectedFilterColorKey={selectedFilterColorKey}
        selectedKeys={selectedKeys}
        suggestionLabels={suggestionLabels}
        conditionOperatorNeedsValue={conditionOperatorNeedsValue}
        getDefaultConditionValueOperator={getDefaultConditionValueOperator}
        onApply={applyDraftCriterion}
        onAutoApplyChange={setAutoApply}
        onClear={clearDraftCriterion}
        onRelationChange={updateConditionRelation}
        onSearchChange={setSearch}
        onSelectFilterColor={switchToColorMode}
        onToggleAllVisible={toggleAllVisibleOptions}
        onToggleOption={toggleValueOption}
        onUpdateCondition={updateCondition}
      />
    </FilterHeaderMenuShell>
  );
}
