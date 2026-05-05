import { createPortal } from "react-dom";
import {
  useCallback,
  useDeferredValue,
  useEffect,
  useId,
  useLayoutEffect,
  useMemo,
  useRef,
  useState,
  type KeyboardEvent as ReactKeyboardEvent,
} from "react";
import type {
  FilterColumnValueType,
  FilterHeaderColorOption,
  FilterHeaderOption,
  FilterMenuConditionDraft,
  FilterMenuConditionOperatorKey,
  FilterMenuConditionRelation,
  FilterMenuDraftInput,
  FilterMenuMode,
  WorksheetColorTarget,
  WorksheetFilterCriterion,
  WorksheetFilterSort,
} from "./spreadsheet-ui-session";
import { SearchIcon } from "./icons";
import {
  focusMenuElement,
  focusRelativeMenuElement,
  getOwnedMenuFocusableElements,
} from "./menu-keyboard";
import { useUiStrings } from "./ui-i18n";
import { useFilterHeaderMenuModel } from "./use-filter-header-menu-model";
import {
  MenuSelect,
  MenuTextInput,
  SectionLabel,
  fieldBaseClasses,
} from "./filter-header-menu-controls";
import {
  FilterHeaderMenuColorFilterRow,
  FilterHeaderMenuSortSection,
} from "./filter-header-menu-color-sections";
import {
  EMPTY_CONDITION,
  clickFocusedToggleControl,
  getConditionOperatorLabel,
  isOwnedMenuTarget,
  setsEqual,
  shouldKeepNativeControlKeyHandling,
} from "./filter-header-menu-utils";

const MENU_WIDTH = 320;
const VIEWPORT_PADDING = 8;
const MENU_OWNER_ID = "filter-header-menu";

interface FilterHeaderMenuProps {
  x: number;
  y: number;
  columnLabel: string;
  options: FilterHeaderOption[];
  sortColorOptions: FilterHeaderColorOption[];
  filterColorOptions: FilterHeaderColorOption[];
  columnValueType: FilterColumnValueType;
  activeCriterion?: WorksheetFilterCriterion;
  activeSort?: WorksheetFilterSort;
  onSortAscending: () => boolean;
  onSortDescending: () => boolean;
  onSortByColor: (target: WorksheetColorTarget, color?: string) => boolean;
  onApplyCriterion: (criterion: WorksheetFilterCriterion | null) => void;
  onClearFilter: () => void;
  onClose: () => void;
  onReturnFocus?: () => void;
}

export function FilterHeaderMenu({
  x,
  y,
  columnLabel,
  options,
  sortColorOptions,
  filterColorOptions,
  columnValueType,
  activeCriterion,
  activeSort,
  onSortAscending,
  onSortDescending,
  onSortByColor,
  onApplyCriterion,
  onClearFilter,
  onClose,
  onReturnFocus,
}: FilterHeaderMenuProps) {
  const { t } = useUiStrings();
  const rootRef = useRef<HTMLDivElement>(null);
  const searchInputRef = useRef<HTMLInputElement>(null);
  const selectAllRef = useRef<HTMLInputElement>(null);
  const valueListId = useId();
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
    options,
    filterColorOptions,
    columnValueType,
    activeCriterion,
  });
  const [position, setPosition] = useState({ left: x, top: y });
  const [search, setSearch] = useState("");
  const [autoApply, setAutoApply] = useState(true);
  const [mode, setMode] = useState<FilterMenuMode>(initialDraftState.mode);
  const [relation, setRelation] = useState<FilterMenuConditionRelation>(initialDraftState.relation);
  const [selectedKeys, setSelectedKeys] = useState<Set<string>>(new Set(initialDraftState.selectedKeys));
  const [firstCondition, setFirstCondition] = useState<FilterMenuConditionDraft>(initialDraftState.firstCondition);
  const [secondCondition, setSecondCondition] = useState<FilterMenuConditionDraft>(initialDraftState.secondCondition);
  const [selectedFilterColorKey, setSelectedFilterColorKey] = useState(initialDraftState.selectedFilterColorKey);
  const [menuDismissTick, setMenuDismissTick] = useState(0);
  const deferredSearch = useDeferredValue(search.trim().toLowerCase());
  const firstConditionReady = isConditionReady(firstCondition);
  const firstConditionNeedsValue = conditionOperatorNeedsValue(firstCondition.operator);
  const secondConditionNeedsValue = conditionOperatorNeedsValue(secondCondition.operator);

  const closeAndRestoreFocus = useCallback(() => {
    onClose();
    if (!onReturnFocus || typeof window === "undefined") return;

    const schedule = window.requestAnimationFrame
      ?? ((callback: FrameRequestCallback) => window.setTimeout(() => callback(0), 0));
    schedule(() => onReturnFocus());
  }, [onClose, onReturnFocus]);

  useEffect(() => {
    setMode(initialDraftState.mode);
    setRelation(initialDraftState.relation);
    setSelectedKeys(new Set(initialDraftState.selectedKeys));
    setFirstCondition(initialDraftState.firstCondition);
    setSecondCondition(initialDraftState.secondCondition);
    setSelectedFilterColorKey(initialDraftState.selectedFilterColorKey);
    setAutoApply(true);
    setSearch("");
    setMenuDismissTick(0);
  }, [initialDraftState]);

  useEffect(() => {
    searchInputRef.current?.focus();
    searchInputRef.current?.select();
  }, []);

  useEffect(() => {
    if (firstConditionReady) return;
    if (secondCondition.operator !== "chooseOne" || secondCondition.value !== "") {
      setSecondCondition({ ...EMPTY_CONDITION });
    }
    if (relation !== "and") {
      setRelation("and");
    }
  }, [firstConditionReady, relation, secondCondition.operator, secondCondition.value]);

  useLayoutEffect(() => {
    if (typeof window === "undefined") return;

    const menuHeight = rootRef.current?.offsetHeight ?? 640;
    const left = Math.min(
      window.innerWidth - MENU_WIDTH - VIEWPORT_PADDING,
      Math.max(VIEWPORT_PADDING, x),
    );
    const top = Math.min(
      window.innerHeight - menuHeight - VIEWPORT_PADDING,
      Math.max(VIEWPORT_PADDING, y),
    );
    setPosition({ left, top });
  }, [x, y, options.length, deferredSearch]);

  useEffect(() => {
    const handlePointerDown = (event: PointerEvent) => {
      if ((event.target as HTMLElement | null)?.closest(`[data-menu-owned-by="${MENU_OWNER_ID}"]`)) return;
      onClose();
    };
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key === "Escape") {
        const target = event.target instanceof HTMLElement ? event.target : null;
        if (target?.closest(`[data-menu-portal-owned-by="${MENU_OWNER_ID}"]`)) {
          return;
        }
        event.preventDefault();
        closeAndRestoreFocus();
        return;
      }

      if (event.key !== "Tab") return;
      if (!isOwnedMenuTarget(event.target, MENU_OWNER_ID)) return;

      const focusable = getOwnedMenuFocusableElements(MENU_OWNER_ID);
      if (focusable.length === 0) return;

      const activeElement = document.activeElement instanceof HTMLElement
        ? document.activeElement
        : null;
      const activeIndex = activeElement ? focusable.indexOf(activeElement) : -1;
      const shouldWrapBackward = event.shiftKey && activeIndex <= 0;
      const shouldWrapForward = !event.shiftKey && activeIndex === focusable.length - 1;
      if (!shouldWrapBackward && !shouldWrapForward && activeIndex !== -1) return;

      event.preventDefault();
      focusMenuElement(event.shiftKey ? focusable[focusable.length - 1] : focusable[0]);
    };
    const handleWindowChange = () => onClose();

    document.addEventListener("pointerdown", handlePointerDown);
    document.addEventListener("keydown", handleKeyDown);
    window.addEventListener("blur", handleWindowChange);
    window.addEventListener("resize", handleWindowChange);
    window.addEventListener("scroll", handleWindowChange, true);

    return () => {
      document.removeEventListener("pointerdown", handlePointerDown);
      document.removeEventListener("keydown", handleKeyDown);
      window.removeEventListener("blur", handleWindowChange);
      window.removeEventListener("resize", handleWindowChange);
      window.removeEventListener("scroll", handleWindowChange, true);
    };
  }, [closeAndRestoreFocus, onClose]);

  const filteredOptions = useMemo(() => {
    if (!deferredSearch) return options;
    return options.filter((option) => option.label.toLowerCase().includes(deferredSearch));
  }, [deferredSearch, options]);

  const draftInput = useMemo<FilterMenuDraftInput>(() => ({
    mode,
    relation,
    firstCondition,
    secondCondition,
    selectedKeys,
    selectedFilterColorKey,
  }), [firstCondition, mode, relation, secondCondition, selectedFilterColorKey, selectedKeys]);

  const draftCriterion = useMemo(
    () => buildCriterion(draftInput),
    [buildCriterion, draftInput],
  );

  useEffect(() => {
    if (
      !autoApply
      || draftCriterion === undefined
      || areCriteriaEqual(draftCriterion, activeCriterion)
    ) {
      return;
    }
    onApplyCriterion(draftCriterion ?? null);
  }, [activeCriterion, areCriteriaEqual, autoApply, draftCriterion, onApplyCriterion]);

  const visibleAllSelected = filteredOptions.length > 0 && filteredOptions.every((option) => selectedKeys.has(option.key));
  const visibleSomeSelected = filteredOptions.some((option) => selectedKeys.has(option.key));

  useEffect(() => {
    if (!selectAllRef.current) return;
    selectAllRef.current.indeterminate = visibleSomeSelected && !visibleAllSelected;
  }, [visibleAllSelected, visibleSomeSelected]);

  const suggestionLabels = useMemo(
    () => [...new Set(options.map((option) => option.label).filter((label) => label.trim() !== ""))],
    [options],
  );

  const isUiDirty = (
    mode !== initialDraftState.mode
    || relation !== initialDraftState.relation
    || !setsEqual(selectedKeys, initialDraftState.selectedKeys)
    || firstCondition.operator !== initialDraftState.firstCondition.operator
    || firstCondition.value !== initialDraftState.firstCondition.value
    || secondCondition.operator !== initialDraftState.secondCondition.operator
    || secondCondition.value !== initialDraftState.secondCondition.value
    || selectedFilterColorKey !== initialDraftState.selectedFilterColorKey
  );

  const canApply = (
    !autoApply
    && draftCriterion !== undefined
    && !areCriteriaEqual(draftCriterion, activeCriterion)
  );
  const canClear = Boolean(activeCriterion) || isUiDirty;
  const selectionSummary = t("filterMenu.selectionSummary", {
    selected: selectedKeys.size,
    total: options.length,
  });

  function resetConditionDrafts(nextRelation: FilterMenuConditionRelation = "and") {
    setRelation(nextRelation);
    setFirstCondition({ ...EMPTY_CONDITION });
    setSecondCondition({ ...EMPTY_CONDITION });
  }

  function switchToValuesMode() {
    setMode("values");
    resetConditionDrafts();
    setSelectedFilterColorKey("");
  }

  function switchToConditionsMode() {
    setMode("conditions");
    setSelectedKeys(getDefaultSelectedKeys());
    setSelectedFilterColorKey("");
  }

  function switchToColorMode(nextSelectedFilterColorKey: string) {
    setMode("color");
    resetConditionDrafts();
    setSelectedKeys(getDefaultSelectedKeys());
    setSelectedFilterColorKey(nextSelectedFilterColorKey);
  }

  function updateCondition(index: 0 | 1, nextDraft: FilterMenuConditionDraft) {
    switchToConditionsMode();
    if (index === 0) {
      setFirstCondition(nextDraft);
      return;
    }
    setSecondCondition(nextDraft);
  }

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

    const focusable = getOwnedMenuFocusableElements(MENU_OWNER_ID);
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

  if (typeof document === "undefined") {
    return null;
  }

  return createPortal(
    <div
      ref={rootRef}
      data-testid="filter-header-menu"
      data-menu-owned-by={MENU_OWNER_ID}
      id={MENU_OWNER_ID}
      role="dialog"
      aria-modal="true"
      aria-label={t("filterMenu.optionsForColumn", { label: columnLabel })}
      onPointerDownCapture={(event) => {
        if ((event.target as HTMLElement | null)?.closest(`[data-menu-portal-owned-by="${MENU_OWNER_ID}"]`)) {
          return;
        }
        setMenuDismissTick((current) => current + 1);
      }}
      onPointerDown={(event) => event.stopPropagation()}
      onMouseDown={(event) => event.stopPropagation()}
      onKeyDown={handleDialogKeyDown}
      className="fixed z-[72] overflow-hidden rounded-[18px] border border-gray-300 bg-white shadow-[0_18px_48px_rgba(15,23,42,0.22)]"
      style={{
        left: `${position.left}px`,
        top: `${position.top}px`,
        width: `${MENU_WIDTH}px`,
      }}
    >
      <div className="border-b border-gray-200 px-3.5 py-1.5 text-center">
        <div className="truncate text-[16px] font-medium text-gray-800">{columnLabel}</div>
      </div>

      <div className="max-h-[min(72vh,620px)] overflow-y-auto px-3.5 py-3">
        <FilterHeaderMenuSortSection
          ownerId={MENU_OWNER_ID}
          menuDismissTick={menuDismissTick}
          sortColorOptions={sortColorOptions}
          activeSort={activeSort}
          onSortAscending={onSortAscending}
          onSortDescending={onSortDescending}
          onSortByColor={onSortByColor}
          onCloseAndRestoreFocus={closeAndRestoreFocus}
        />

        <div className="my-3 h-px bg-gray-200" />

        <section className="space-y-2.5">
          <SectionLabel>{t("filterMenu.filterSection")}</SectionLabel>

          <FilterHeaderMenuColorFilterRow
            ownerId={MENU_OWNER_ID}
            menuDismissTick={menuDismissTick}
            filterColorOptions={filterColorOptions}
            activeCriterion={activeCriterion}
            selectedFilterColorKey={selectedFilterColorKey}
            onSelectFilterColor={switchToColorMode}
          />

          <div className="grid grid-cols-[minmax(0,1fr)_minmax(0,1fr)] gap-2">
            <MenuSelect
              data-testid="filter-header-menu-condition-0-operator"
              aria-label={t("filterMenu.operatorLabel", { label: columnLabel })}
              value={firstCondition.operator}
              onChange={(event) => {
                const nextOperator = event.target.value as FilterMenuConditionOperatorKey;
                updateCondition(0, {
                  operator: nextOperator,
                  value: conditionOperatorNeedsValue(nextOperator)
                    ? firstCondition.value
                    : "",
                });
              }}
            >
              <option value="chooseOne">{t("filterMenu.chooseOne")}</option>
              {conditionOperators.map((operator) => (
                <option key={operator} value={operator}>
                  {getConditionOperatorLabel(t, operator)}
                </option>
              ))}
            </MenuSelect>
            <MenuTextInput
              data-testid="filter-header-menu-condition-0-value"
              aria-label={t("filterMenu.valueLabel", { label: columnLabel })}
              list={valueListId}
              placeholder={firstConditionNeedsValue
                ? columnValueType === "date"
                  ? t("filterMenu.datePlaceholder")
                  : t("filterMenu.valuePlaceholder")
                : ""}
              disabled={!firstConditionNeedsValue}
              value={firstCondition.value}
              onChange={(event) => {
                updateCondition(0, {
                  operator: firstCondition.operator === "chooseOne"
                    ? getDefaultConditionValueOperator()
                    : firstCondition.operator,
                  value: event.target.value,
                });
              }}
            />
          </div>

          {firstConditionReady ? (
            <>
              <div className="flex items-center justify-center gap-4">
                <label className="inline-flex cursor-pointer items-center gap-1.5 text-[12px] font-medium text-gray-700">
                  <input
                    type="radio"
                    name="filter-header-condition-relation"
                    data-testid="filter-header-menu-condition-relation-and"
                    checked={relation === "and"}
                    onChange={() => {
                      switchToConditionsMode();
                      setRelation("and");
                    }}
                    className="h-3.5 w-3.5 accent-blue-600"
                  />
                  <span>{t("filterMenu.and")}</span>
                </label>
                <label className="inline-flex cursor-pointer items-center gap-1.5 text-[12px] font-medium text-gray-700">
                  <input
                    type="radio"
                    name="filter-header-condition-relation"
                    data-testid="filter-header-menu-condition-relation-or"
                    checked={relation === "or"}
                    onChange={() => {
                      switchToConditionsMode();
                      setRelation("or");
                    }}
                    className="h-3.5 w-3.5 accent-blue-600"
                  />
                  <span>{t("filterMenu.or")}</span>
                </label>
              </div>

              <div className="grid grid-cols-[minmax(0,1fr)_minmax(0,1fr)] gap-2">
                <MenuSelect
                  data-testid="filter-header-menu-condition-1-operator"
                  aria-label={t("filterMenu.operatorLabel", { label: columnLabel })}
                  value={secondCondition.operator}
                  onChange={(event) => {
                    const nextOperator = event.target.value as FilterMenuConditionOperatorKey;
                    updateCondition(1, {
                      operator: nextOperator,
                      value: conditionOperatorNeedsValue(nextOperator)
                        ? secondCondition.value
                        : "",
                    });
                  }}
                >
                  <option value="chooseOne">{t("filterMenu.chooseOne")}</option>
                  {conditionOperators.map((operator) => (
                    <option key={operator} value={operator}>
                      {getConditionOperatorLabel(t, operator)}
                    </option>
                  ))}
                </MenuSelect>
                <MenuTextInput
                  data-testid="filter-header-menu-condition-1-value"
                  aria-label={t("filterMenu.valueLabel", { label: columnLabel })}
                  list={valueListId}
                  placeholder={secondConditionNeedsValue
                    ? columnValueType === "date"
                      ? t("filterMenu.datePlaceholder")
                      : t("filterMenu.valuePlaceholder")
                    : ""}
                  disabled={!secondConditionNeedsValue}
                  value={secondCondition.value}
                  onChange={(event) => {
                    updateCondition(1, {
                      operator: secondCondition.operator === "chooseOne"
                        ? getDefaultConditionValueOperator()
                        : secondCondition.operator,
                      value: event.target.value,
                    });
                  }}
                />
              </div>
            </>
          ) : null}

          <datalist id={valueListId}>
            {suggestionLabels.map((label) => (
              <option key={label} value={label} />
            ))}
          </datalist>

          <div className="relative">
            <span className="pointer-events-none absolute inset-y-0 left-2.5 flex items-center">
              <SearchIcon />
            </span>
            <input
              ref={searchInputRef}
              data-testid="filter-header-menu-search"
              aria-label={t("filterMenu.searchLabel", { label: columnLabel })}
              type="text"
              value={search}
              onChange={(event) => setSearch(event.target.value)}
              placeholder={t("filterMenu.searchPlaceholder")}
              className={`${fieldBaseClasses()} pl-7`}
            />
          </div>

          <div className="rounded-lg border border-gray-200 bg-white">
            <div className="max-h-52 overflow-y-auto px-2 py-1.5">
              <label className="mb-1 flex cursor-pointer items-center gap-2 rounded-md px-1.5 py-0.5 text-[12px] text-gray-800 hover:bg-gray-50">
                <input
                  ref={selectAllRef}
                  type="checkbox"
                  data-testid="filter-header-menu-select-all-checkbox"
                  checked={visibleAllSelected}
                  onChange={(event) => {
                    switchToValuesMode();
                    setSelectedKeys((current) => {
                      const next = new Set(current);
                      for (const option of filteredOptions) {
                        if (event.target.checked) {
                          next.add(option.key);
                        } else {
                          next.delete(option.key);
                        }
                        }
                      return next;
                    });
                  }}
                  className="h-3.5 w-3.5 rounded border-gray-300 accent-blue-600"
                />
                <span>{t("filterMenu.selectAllCheckbox")}</span>
              </label>

              {filteredOptions.length > 0 ? (
                filteredOptions.map((option, index) => {
                  const checked = selectedKeys.has(option.key);
                  const inputId = `filter-header-menu-option-${index}`;
                  return (
                    <div
                      key={option.key}
                      data-testid={`filter-header-menu-option-${index}`}
                      className="flex items-center gap-2 rounded-md px-1.5 py-0.5 hover:bg-gray-50"
                    >
                      <input
                        id={inputId}
                        type="checkbox"
                        checked={checked}
                        onChange={(event) => {
                          switchToValuesMode();
                          setSelectedKeys((current) => {
                            const next = new Set(current);
                            if (event.target.checked) {
                              next.add(option.key);
                            } else {
                              next.delete(option.key);
                            }
                            return next;
                          });
                        }}
                        className="h-3.5 w-3.5 rounded border-gray-300 accent-blue-600"
                      />
                      <label htmlFor={inputId} className="min-w-0 flex-1 cursor-pointer truncate text-[12px] text-gray-800">
                        {option.label}
                      </label>
                      <span className="shrink-0 text-[11px] text-gray-400">{option.count}</span>
                    </div>
                  );
                })
              ) : (
                <div className="px-2 py-4 text-center text-[12px] text-gray-400">{t("filterMenu.noMatches")}</div>
              )}
            </div>
          </div>

          <div className="flex items-center justify-between gap-2 pt-0.5">
            <label className="inline-flex cursor-pointer items-center gap-1.5 text-[12px] font-medium text-gray-800">
              <input
                type="checkbox"
                data-testid="filter-header-menu-auto-apply"
                aria-label={t("filterMenu.autoApplyLabel", { label: columnLabel })}
                checked={autoApply}
                onChange={(event) => setAutoApply(event.target.checked)}
                className="h-3.5 w-3.5 rounded border-gray-300 accent-blue-600"
              />
              <span>{t("filterMenu.autoApply")}</span>
            </label>
            <div className="text-[11px] text-gray-500">{selectionSummary}</div>
          </div>

          <div className="grid grid-cols-2 gap-2.5">
            <button
              type="button"
              data-testid="filter-header-menu-apply"
              disabled={!canApply}
              className={`h-[30px] rounded-md px-2 text-[12px] font-medium transition ${
                canApply
                  ? "bg-blue-600 text-white hover:bg-blue-700"
                  : "cursor-not-allowed bg-gray-100 text-gray-400"
              }`}
              onClick={() => {
                if (!canApply || draftCriterion === undefined) return;
                onApplyCriterion(draftCriterion ?? null);
              }}
            >
              {t("filterMenu.applyFilter")}
            </button>
            <button
              type="button"
              data-testid="filter-header-menu-clear-filter"
              disabled={!canClear}
              className={`h-[30px] rounded-md border px-2 text-[12px] font-medium transition ${
                canClear
                  ? "border-gray-300 bg-white text-gray-800 hover:bg-gray-50"
                  : "cursor-not-allowed border-gray-200 bg-gray-100 text-gray-400"
              }`}
              onClick={() => {
                if (!canClear) return;
                setMode("values");
                setRelation("and");
                setSelectedKeys(getDefaultSelectedKeys());
                setFirstCondition({ ...EMPTY_CONDITION });
                setSecondCondition({ ...EMPTY_CONDITION });
                setSelectedFilterColorKey("");
                if (activeCriterion) {
                  onClearFilter();
                }
              }}
            >
              {t("filterMenu.clearFilter")}
            </button>
          </div>
        </section>
      </div>
    </div>,
    document.body,
  );
}
