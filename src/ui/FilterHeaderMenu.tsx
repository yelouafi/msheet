import { createPortal } from "react-dom";
import {
  useDeferredValue,
  useEffect,
  useId,
  useLayoutEffect,
  useMemo,
  useRef,
  useState,
  type InputHTMLAttributes,
  type ReactNode,
  type SelectHTMLAttributes,
} from "react";
import type {
  WorksheetFilterCriterion,
  WorksheetFilterLeafCriterion,
} from "../engine/core/types";
import {
  getWorksheetFilterCriterionKey,
  worksheetFilterCriteriaEqual,
} from "../engine/filters";
import {
  ChevronDownIcon,
  SearchIcon,
  SortAscendingIcon,
  SortDescendingIcon,
} from "./icons";
import { useUiStrings } from "./ui-i18n";

const MENU_WIDTH = 352;
const VIEWPORT_PADDING = 8;

type DraftMode = "values" | "conditions";
type ConditionRelation = "and" | "or";
type ConditionOperatorKey =
  | "chooseOne"
  | "equals"
  | "notEquals"
  | "beginsWith"
  | "notBeginsWith"
  | "endsWith"
  | "notEndsWith"
  | "contains"
  | "notContains";

interface ConditionDraft {
  operator: ConditionOperatorKey;
  value: string;
}

interface FilterDraftState {
  mode: DraftMode;
  relation: ConditionRelation;
  firstCondition: ConditionDraft;
  secondCondition: ConditionDraft;
  selectedKeys: Set<string>;
}

export interface FilterHeaderOption {
  key: string;
  label: string;
  count: number;
  criterion: WorksheetFilterCriterion;
}

interface FilterHeaderMenuProps {
  x: number;
  y: number;
  columnLabel: string;
  options: FilterHeaderOption[];
  activeCriterion?: WorksheetFilterCriterion;
  onSortAscending: () => boolean;
  onSortDescending: () => boolean;
  onApplyCriterion: (criterion: WorksheetFilterCriterion | null) => void;
  onClearFilter: () => void;
  onClose: () => void;
}

const EMPTY_CONDITION: ConditionDraft = { operator: "chooseOne", value: "" };
const SUPPORTED_CONDITION_TYPES = new Set<ConditionOperatorKey>([
  "equals",
  "notEquals",
  "beginsWith",
  "notBeginsWith",
  "endsWith",
  "notEndsWith",
  "contains",
  "notContains",
]);

function buildDefaultSelection(options: FilterHeaderOption[]): Set<string> {
  return new Set(options.map((option) => option.key));
}

function getInitialSelection(
  options: FilterHeaderOption[],
  activeCriterion?: WorksheetFilterCriterion,
): Set<string> {
  if (!activeCriterion) return buildDefaultSelection(options);

  switch (activeCriterion.type) {
    case "blank":
    case "equals":
      return new Set(
        options
          .filter((option) => getWorksheetFilterCriterionKey(option.criterion) === getWorksheetFilterCriterionKey(activeCriterion))
          .map((option) => option.key),
      );
    case "oneOf": {
      const selectedKeys = new Set<string>();
      if (activeCriterion.includeBlank) {
        const blankKey = getWorksheetFilterCriterionKey({ type: "blank" });
        for (const option of options) {
          if (getWorksheetFilterCriterionKey(option.criterion) === blankKey) {
            selectedKeys.add(option.key);
          }
        }
      }

      for (const value of activeCriterion.values) {
        const equalsKey = getWorksheetFilterCriterionKey({ type: "equals", value });
        for (const option of options) {
          if (getWorksheetFilterCriterionKey(option.criterion) === equalsKey) {
            selectedKeys.add(option.key);
          }
        }
      }
      return selectedKeys;
    }
    default:
      return buildDefaultSelection(options);
  }
}

function setsEqual(left: ReadonlySet<string>, right: ReadonlySet<string>): boolean {
  if (left.size !== right.size) return false;
  for (const key of left) {
    if (!right.has(key)) return false;
  }
  return true;
}

function buildCriterionFromSelection(
  options: FilterHeaderOption[],
  selectedKeys: ReadonlySet<string>,
): WorksheetFilterCriterion | null {
  if (selectedKeys.size === 0 || selectedKeys.size === options.length) {
    return null;
  }

  const selectedOptions = options.filter((option) => selectedKeys.has(option.key));
  if (selectedOptions.length === 1) {
    return selectedOptions[0]?.criterion ?? null;
  }

  const values: Array<string | number | boolean> = [];
  let includeBlank = false;
  for (const option of selectedOptions) {
    if (option.criterion.type === "blank") {
      includeBlank = true;
      continue;
    }
    if (option.criterion.type === "equals") {
      values.push(option.criterion.value);
    }
  }

  return {
    type: "oneOf",
    values,
    includeBlank: includeBlank || undefined,
  };
}

function isSupportedConditionCriterion(
  criterion: WorksheetFilterCriterion,
): criterion is Extract<
  WorksheetFilterLeafCriterion,
  { type: Exclude<ConditionOperatorKey, "chooseOne"> }
> {
  return SUPPORTED_CONDITION_TYPES.has(criterion.type as ConditionOperatorKey);
}

function draftFromCriterion(criterion: WorksheetFilterCriterion | undefined): ConditionDraft {
  if (!criterion || !isSupportedConditionCriterion(criterion)) {
    return { ...EMPTY_CONDITION };
  }

  return {
    operator: criterion.type,
    value: String(criterion.value),
  };
}

function getInitialDraftState(
  options: FilterHeaderOption[],
  activeCriterion?: WorksheetFilterCriterion,
): FilterDraftState {
  const selectedKeys = getInitialSelection(options, activeCriterion);

  if (activeCriterion?.type === "compound") {
    const firstCondition = draftFromCriterion(activeCriterion.criteria[0]);
    const secondCondition = draftFromCriterion(activeCriterion.criteria[1]);
    if (firstCondition.operator !== "chooseOne" && secondCondition.operator !== "chooseOne") {
      return {
        mode: "conditions",
        relation: activeCriterion.operator,
        firstCondition,
        secondCondition,
        selectedKeys,
      };
    }
  }

  if (activeCriterion && isSupportedConditionCriterion(activeCriterion) && activeCriterion.type !== "equals") {
    return {
      mode: "conditions",
      relation: "and",
      firstCondition: draftFromCriterion(activeCriterion),
      secondCondition: { ...EMPTY_CONDITION },
      selectedKeys,
    };
  }

  return {
    mode: "values",
    relation: "and",
    firstCondition: { ...EMPTY_CONDITION },
    secondCondition: { ...EMPTY_CONDITION },
    selectedKeys,
  };
}

function buildLeafCriterionFromCondition(
  draft: ConditionDraft,
): WorksheetFilterLeafCriterion | null | undefined {
  if (draft.operator === "chooseOne") return null;

  const value = draft.value.trim();
  if (value === "") return undefined;

  return {
    type: draft.operator,
    value,
  };
}

function isConditionReady(draft: ConditionDraft): boolean {
  return draft.operator !== "chooseOne" && draft.value.trim() !== "";
}

function buildCriterionFromConditions(
  firstCondition: ConditionDraft,
  secondCondition: ConditionDraft,
  relation: ConditionRelation,
): WorksheetFilterCriterion | null | undefined {
  const first = buildLeafCriterionFromCondition(firstCondition);
  const second = buildLeafCriterionFromCondition(secondCondition);

  if (first === undefined) {
    return undefined;
  }
  if (!first) {
    return null;
  }
  if (second === undefined) {
    return undefined;
  }
  if (!second) {
    return first;
  }

  return {
    type: "compound",
    operator: relation,
    criteria: [first, second],
  };
}

function criteriaEqualish(
  left: WorksheetFilterCriterion | null | undefined,
  right: WorksheetFilterCriterion | null | undefined,
): boolean {
  return worksheetFilterCriteriaEqual(left ?? undefined, right ?? undefined);
}

function fieldBaseClasses(disabled?: boolean): string {
  return `h-[30px] w-full rounded-md border px-2 text-[12px] outline-none transition ${
    disabled
      ? "border-gray-200 bg-gray-100 text-gray-400"
      : "border-gray-300 bg-white text-gray-800 focus:border-emerald-500 focus:ring-2 focus:ring-emerald-100"
  }`;
}

function MenuSelect({
  children,
  className = "",
  ...props
}: SelectHTMLAttributes<HTMLSelectElement>) {
  return (
    <div className="relative">
      <select
        {...props}
        className={`${fieldBaseClasses(props.disabled)} appearance-none pr-7 ${className}`.trim()}
      >
        {children}
      </select>
      <span className="pointer-events-none absolute inset-y-0 right-2 flex items-center text-gray-500">
        <ChevronDownIcon />
      </span>
    </div>
  );
}

function MenuTextInput(props: InputHTMLAttributes<HTMLInputElement>) {
  return (
    <input
      {...props}
      className={`${fieldBaseClasses(props.disabled)} ${props.className ?? ""}`.trim()}
    />
  );
}

function SectionLabel({ children }: { children: ReactNode }) {
  return <div className="text-[9px] font-semibold uppercase tracking-[0.08em] text-gray-500">{children}</div>;
}

function SortButton({
  testId,
  icon,
  label,
  onClick,
}: {
  testId: string;
  icon: ReactNode;
  label: string;
  onClick: () => void;
}) {
  return (
    <button
      type="button"
      data-testid={testId}
      className="inline-flex h-8 items-center justify-center gap-1 rounded-md border border-gray-300 bg-white px-2 text-[12px] font-medium text-gray-800 shadow-sm transition hover:bg-gray-50"
      onClick={onClick}
    >
      {icon}
      <span>{label}</span>
    </button>
  );
}

export function FilterHeaderMenu({
  x,
  y,
  columnLabel,
  options,
  activeCriterion,
  onSortAscending,
  onSortDescending,
  onApplyCriterion,
  onClearFilter,
  onClose,
}: FilterHeaderMenuProps) {
  const { t } = useUiStrings();
  const rootRef = useRef<HTMLDivElement>(null);
  const searchInputRef = useRef<HTMLInputElement>(null);
  const selectAllRef = useRef<HTMLInputElement>(null);
  const valueListId = useId();
  const initialDraftState = useMemo(
    () => getInitialDraftState(options, activeCriterion),
    [activeCriterion, options],
  );
  const [position, setPosition] = useState({ left: x, top: y });
  const [search, setSearch] = useState("");
  const [autoApply, setAutoApply] = useState(true);
  const [mode, setMode] = useState<DraftMode>(initialDraftState.mode);
  const [relation, setRelation] = useState<ConditionRelation>(initialDraftState.relation);
  const [selectedKeys, setSelectedKeys] = useState<Set<string>>(new Set(initialDraftState.selectedKeys));
  const [firstCondition, setFirstCondition] = useState<ConditionDraft>(initialDraftState.firstCondition);
  const [secondCondition, setSecondCondition] = useState<ConditionDraft>(initialDraftState.secondCondition);
  const deferredSearch = useDeferredValue(search.trim().toLowerCase());
  const firstConditionReady = isConditionReady(firstCondition);

  useEffect(() => {
    setMode(initialDraftState.mode);
    setRelation(initialDraftState.relation);
    setSelectedKeys(new Set(initialDraftState.selectedKeys));
    setFirstCondition(initialDraftState.firstCondition);
    setSecondCondition(initialDraftState.secondCondition);
    setAutoApply(true);
    setSearch("");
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
      if (rootRef.current?.contains(event.target as Node)) return;
      onClose();
    };
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key === "Escape") onClose();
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
  }, [onClose]);

  const filteredOptions = useMemo(() => {
    if (!deferredSearch) return options;
    return options.filter((option) => option.label.toLowerCase().includes(deferredSearch));
  }, [deferredSearch, options]);

  const draftCriterion = useMemo(() => (
    mode === "values"
      ? buildCriterionFromSelection(options, selectedKeys)
      : buildCriterionFromConditions(firstCondition, secondCondition, relation)
  ), [firstCondition, mode, options, relation, secondCondition, selectedKeys]);

  useEffect(() => {
    if (!autoApply || draftCriterion === undefined || criteriaEqualish(draftCriterion, activeCriterion)) {
      return;
    }
    onApplyCriterion(draftCriterion ?? null);
  }, [activeCriterion, autoApply, draftCriterion, onApplyCriterion]);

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
  );

  const canApply = !autoApply && draftCriterion !== undefined && !criteriaEqualish(draftCriterion, activeCriterion);
  const canClear = Boolean(activeCriterion) || isUiDirty;
  const selectionSummary = t("filterMenu.selectionSummary", {
    selected: selectedKeys.size,
    total: options.length,
  });

  function resetConditionDrafts(nextRelation: ConditionRelation = "and") {
    setRelation(nextRelation);
    setFirstCondition({ ...EMPTY_CONDITION });
    setSecondCondition({ ...EMPTY_CONDITION });
  }

  function switchToValuesMode() {
    setMode("values");
    resetConditionDrafts();
  }

  function switchToConditionsMode() {
    setMode("conditions");
    setSelectedKeys(buildDefaultSelection(options));
  }

  function updateCondition(index: 0 | 1, nextDraft: ConditionDraft) {
    switchToConditionsMode();
    if (index === 0) {
      setFirstCondition(nextDraft);
      return;
    }
    setSecondCondition(nextDraft);
  }

  if (typeof document === "undefined") {
    return null;
  }

  return createPortal(
    <div
      ref={rootRef}
      data-testid="filter-header-menu"
      role="dialog"
      aria-label={t("filterMenu.optionsForColumn", { label: columnLabel })}
      onPointerDown={(event) => event.stopPropagation()}
      onMouseDown={(event) => event.stopPropagation()}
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
        <section className="space-y-2">
          <SectionLabel>{t("filterMenu.sortSection")}</SectionLabel>
          <div className="grid grid-cols-2 gap-2">
            <SortButton
              testId="filter-header-menu-sort-ascending"
              icon={<SortAscendingIcon />}
              label={t("filterMenu.sortAscending")}
              onClick={() => {
                if (onSortAscending()) {
                  onClose();
                }
              }}
            />
            <SortButton
              testId="filter-header-menu-sort-descending"
              icon={<SortDescendingIcon />}
              label={t("filterMenu.sortDescending")}
              onClick={() => {
                if (onSortDescending()) {
                  onClose();
                }
              }}
            />
          </div>
          <div className="grid grid-cols-[78px_minmax(0,1fr)] items-center gap-2">
            <label className="text-[11px] font-medium text-gray-700">{t("filterMenu.byColor")}</label>
            <MenuSelect disabled defaultValue="none" className="capitalize">
              <option value="none">{t("common.none")}</option>
            </MenuSelect>
          </div>
        </section>

        <div className="my-3 h-px bg-gray-200" />

        <section className="space-y-2.5">
          <SectionLabel>{t("filterMenu.filterSection")}</SectionLabel>

          <div className="grid grid-cols-[78px_minmax(0,1fr)] items-center gap-2">
            <label className="text-[11px] font-medium text-gray-700">{t("filterMenu.byColor")}</label>
            <MenuSelect disabled defaultValue="none" className="capitalize">
              <option value="none">{t("common.none")}</option>
            </MenuSelect>
          </div>

          <div className="grid grid-cols-[minmax(0,1fr)_minmax(0,1fr)] gap-2">
            <MenuSelect
              data-testid="filter-header-menu-condition-0-operator"
              aria-label={t("filterMenu.operatorLabel", { label: columnLabel })}
              value={firstCondition.operator}
              onChange={(event) => {
                updateCondition(0, {
                  operator: event.target.value as ConditionOperatorKey,
                  value: event.target.value === "chooseOne" ? "" : firstCondition.value,
                });
              }}
            >
              <option value="chooseOne">{t("filterMenu.chooseOne")}</option>
              <option value="equals">{t("filterMenu.equals")}</option>
              <option value="notEquals">{t("filterMenu.doesNotEqual")}</option>
              <option value="beginsWith">{t("filterMenu.beginsWith")}</option>
              <option value="notBeginsWith">{t("filterMenu.doesNotBeginWith")}</option>
              <option value="endsWith">{t("filterMenu.endsWith")}</option>
              <option value="notEndsWith">{t("filterMenu.doesNotEndWith")}</option>
              <option value="contains">{t("filterMenu.contains")}</option>
              <option value="notContains">{t("filterMenu.doesNotContain")}</option>
            </MenuSelect>
            <MenuTextInput
              data-testid="filter-header-menu-condition-0-value"
              aria-label={t("filterMenu.valueLabel", { label: columnLabel })}
              list={valueListId}
              placeholder={t("filterMenu.valuePlaceholder")}
              value={firstCondition.value}
              onChange={(event) => {
                updateCondition(0, {
                  operator: firstCondition.operator === "chooseOne" ? "equals" : firstCondition.operator,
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
                    className="h-3.5 w-3.5 accent-emerald-600"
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
                    className="h-3.5 w-3.5 accent-emerald-600"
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
                    updateCondition(1, {
                      operator: event.target.value as ConditionOperatorKey,
                      value: event.target.value === "chooseOne" ? "" : secondCondition.value,
                    });
                  }}
                >
                  <option value="chooseOne">{t("filterMenu.chooseOne")}</option>
                  <option value="equals">{t("filterMenu.equals")}</option>
                  <option value="notEquals">{t("filterMenu.doesNotEqual")}</option>
                  <option value="beginsWith">{t("filterMenu.beginsWith")}</option>
                  <option value="notBeginsWith">{t("filterMenu.doesNotBeginWith")}</option>
                  <option value="endsWith">{t("filterMenu.endsWith")}</option>
                  <option value="notEndsWith">{t("filterMenu.doesNotEndWith")}</option>
                  <option value="contains">{t("filterMenu.contains")}</option>
                  <option value="notContains">{t("filterMenu.doesNotContain")}</option>
                </MenuSelect>
                <MenuTextInput
                  data-testid="filter-header-menu-condition-1-value"
                  aria-label={t("filterMenu.valueLabel", { label: columnLabel })}
                  list={valueListId}
                  placeholder={t("filterMenu.valuePlaceholder")}
                  value={secondCondition.value}
                  onChange={(event) => {
                    updateCondition(1, {
                      operator: secondCondition.operator === "chooseOne" ? "equals" : secondCondition.operator,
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
                  className="h-3.5 w-3.5 rounded border-gray-300 accent-emerald-600"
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
                        className="h-3.5 w-3.5 rounded border-gray-300 accent-emerald-600"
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
                className="h-3.5 w-3.5 rounded border-gray-300 accent-emerald-600"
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
                  ? "bg-emerald-600 text-white hover:bg-emerald-700"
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
                setSelectedKeys(buildDefaultSelection(options));
                setFirstCondition({ ...EMPTY_CONDITION });
                setSecondCondition({ ...EMPTY_CONDITION });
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
