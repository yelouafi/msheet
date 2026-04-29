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
  type InputHTMLAttributes,
  type KeyboardEvent as ReactKeyboardEvent,
  type ReactNode,
  type SelectHTMLAttributes,
} from "react";
import type {
  WorksheetColorTarget,
  WorksheetFilterCriterion,
  WorksheetFilterLeafCriterion,
  WorksheetFilterSort,
  WorksheetFilterValue,
} from "@msheet/engine/core/types";
import {
  getWorksheetFilterValueKey,
  getWorksheetFilterCriterionKey,
  worksheetFilterCriteriaEqual,
} from "@msheet/engine/filters";
import { resolveBooleanLiteral } from "@msheet/engine/formula/localization";
import {
  formatTemporalInput,
  parseTemporalInput,
  type DateOrderPreference,
} from "@msheet/engine/temporal";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import {
  CheckIcon,
  ChevronDownIcon,
  ChevronRightIcon,
  SearchIcon,
  SortAscendingIcon,
  SortDescendingIcon,
} from "./icons";
import { MenuSubmenu } from "./MenuSubmenu";
import {
  focusMenuElement,
  focusRelativeMenuElement,
  getOwnedMenuFocusableElements,
} from "./menu-keyboard";
import { useUiStrings } from "./ui-i18n";

const MENU_WIDTH = 320;
const VIEWPORT_PADDING = 8;
const MENU_OWNER_ID = "filter-header-menu";

type DraftMode = "values" | "conditions" | "color";
type ConditionRelation = "and" | "or";
export type FilterColumnValueType = "text" | "number" | "date" | "boolean";
type ConditionOperatorKey =
  | "chooseOne"
  | "equals"
  | "notEquals"
  | "dateEquals"
  | "dateNotEquals"
  | "dateBefore"
  | "dateOnOrBefore"
  | "dateAfter"
  | "dateOnOrAfter"
  | "beginsWith"
  | "notBeginsWith"
  | "endsWith"
  | "notEndsWith"
  | "contains"
  | "notContains"
  | "blank"
  | "nonBlank"
  | "greaterThan"
  | "greaterThanOrEqual"
  | "lessThan"
  | "lessThanOrEqual";
type SupportedConditionOperator = Exclude<ConditionOperatorKey, "chooseOne">;
type EmptyConditionOperator = Extract<ConditionOperatorKey, "blank" | "nonBlank">;
type NumericConditionOperator = Extract<
  ConditionOperatorKey,
  "greaterThan" | "greaterThanOrEqual" | "lessThan" | "lessThanOrEqual"
>;
type DateConditionOperator = Extract<
  ConditionOperatorKey,
  "dateEquals" | "dateNotEquals" | "dateBefore" | "dateOnOrBefore" | "dateAfter" | "dateOnOrAfter"
>;
type TextualConditionOperator = Exclude<
  SupportedConditionOperator,
  EmptyConditionOperator | NumericConditionOperator | DateConditionOperator
>;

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
  selectedFilterColorKey: string;
}

export interface FilterHeaderOption {
  key: string;
  label: string;
  count: number;
  criterion: WorksheetFilterCriterion;
}

export interface FilterHeaderColorOption {
  key: string;
  target: WorksheetColorTarget;
  color: string;
}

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

const EMPTY_CONDITION: ConditionDraft = { operator: "chooseOne", value: "" };
const TEXT_CONDITION_OPERATORS: SupportedConditionOperator[] = [
  "equals",
  "notEquals",
  "beginsWith",
  "notBeginsWith",
  "endsWith",
  "notEndsWith",
  "contains",
  "notContains",
  "blank",
  "nonBlank",
];
const NUMBER_CONDITION_OPERATORS: SupportedConditionOperator[] = [
  "equals",
  "notEquals",
  "greaterThan",
  "greaterThanOrEqual",
  "lessThan",
  "lessThanOrEqual",
  "blank",
  "nonBlank",
];
const DATE_CONDITION_OPERATORS: SupportedConditionOperator[] = [
  "dateEquals",
  "dateNotEquals",
  "dateAfter",
  "dateOnOrAfter",
  "dateBefore",
  "dateOnOrBefore",
  "blank",
  "nonBlank",
];
const BOOLEAN_CONDITION_OPERATORS: SupportedConditionOperator[] = [
  "equals",
  "notEquals",
  "blank",
  "nonBlank",
];
const VALUELESS_CONDITION_OPERATORS = new Set<ConditionOperatorKey>(["blank", "nonBlank"]);
const NUMERIC_CONDITION_OPERATORS = new Set<ConditionOperatorKey>([
  "greaterThan",
  "greaterThanOrEqual",
  "lessThan",
  "lessThanOrEqual",
]);
const DATE_CONDITION_OPERATOR_TYPES = new Set<ConditionOperatorKey>([
  "dateEquals",
  "dateNotEquals",
  "dateBefore",
  "dateOnOrBefore",
  "dateAfter",
  "dateOnOrAfter",
]);
const SUPPORTED_CONDITION_TYPES = new Set<ConditionOperatorKey>([
  "equals",
  "notEquals",
  "dateEquals",
  "dateNotEquals",
  "dateBefore",
  "dateOnOrBefore",
  "dateAfter",
  "dateOnOrAfter",
  "beginsWith",
  "notBeginsWith",
  "endsWith",
  "notEndsWith",
  "contains",
  "notContains",
  "blank",
  "nonBlank",
  "greaterThan",
  "greaterThanOrEqual",
  "lessThan",
  "lessThanOrEqual",
]);

function getConditionOperators(columnValueType: FilterColumnValueType): SupportedConditionOperator[] {
  switch (columnValueType) {
    case "number":
      return NUMBER_CONDITION_OPERATORS;
    case "date":
      return DATE_CONDITION_OPERATORS;
    case "boolean":
      return BOOLEAN_CONDITION_OPERATORS;
    default:
      return TEXT_CONDITION_OPERATORS;
  }
}

function conditionOperatorNeedsValue(operator: ConditionOperatorKey): boolean {
  return operator !== "chooseOne" && !VALUELESS_CONDITION_OPERATORS.has(operator);
}

function getDefaultConditionValueOperator(columnValueType: FilterColumnValueType): SupportedConditionOperator {
  return columnValueType === "date" ? "dateEquals" : "equals";
}

function getConditionOperatorLabel(
  t: ReturnType<typeof useUiStrings>["t"],
  operator: SupportedConditionOperator,
): string {
  switch (operator) {
    case "equals":
      return t("filterMenu.equals");
    case "notEquals":
      return t("filterMenu.doesNotEqual");
    case "dateEquals":
      return t("filterMenu.onDate");
    case "dateNotEquals":
      return t("filterMenu.notOnDate");
    case "dateBefore":
      return t("filterMenu.beforeDate");
    case "dateOnOrBefore":
      return t("filterMenu.onOrBeforeDate");
    case "dateAfter":
      return t("filterMenu.afterDate");
    case "dateOnOrAfter":
      return t("filterMenu.onOrAfterDate");
    case "beginsWith":
      return t("filterMenu.beginsWith");
    case "notBeginsWith":
      return t("filterMenu.doesNotBeginWith");
    case "endsWith":
      return t("filterMenu.endsWith");
    case "notEndsWith":
      return t("filterMenu.doesNotEndWith");
    case "contains":
      return t("filterMenu.contains");
    case "notContains":
      return t("filterMenu.doesNotContain");
    case "blank":
      return t("filterMenu.blank");
    case "nonBlank":
      return t("filterMenu.nonBlank");
    case "greaterThan":
      return t("filterMenu.greaterThan");
    case "greaterThanOrEqual":
      return t("filterMenu.greaterThanOrEqual");
    case "lessThan":
      return t("filterMenu.lessThan");
    case "lessThanOrEqual":
      return t("filterMenu.lessThanOrEqual");
  }
}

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

function getInitialSelectedFilterColorKey(
  options: FilterHeaderColorOption[],
  activeCriterion?: WorksheetFilterCriterion,
): string {
  if (activeCriterion?.type !== "color") {
    return "";
  }

  const activeKey = getWorksheetFilterCriterionKey(activeCriterion);
  return options.find((option) => getWorksheetFilterCriterionKey({
    type: "color",
    target: option.target,
    color: option.color,
  }) === activeKey)?.key ?? "";
}

function buildCriterionFromSelectedColor(
  options: FilterHeaderColorOption[],
  selectedKey: string,
): WorksheetFilterCriterion | null {
  if (!selectedKey) return null;

  const option = options.find((item) => item.key === selectedKey);
  if (!option) return null;

  return {
    type: "color",
    target: option.target,
    color: option.color,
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

function dateOperatorFromNumericCriterion(
  criterion: WorksheetFilterLeafCriterion,
): DateConditionOperator | null {
  switch (criterion.type) {
    case "equals":
      return typeof criterion.value === "number" ? "dateEquals" : null;
    case "notEquals":
      return typeof criterion.value === "number" ? "dateNotEquals" : null;
    case "lessThan":
      return "dateBefore";
    case "lessThanOrEqual":
      return "dateOnOrBefore";
    case "greaterThan":
      return "dateAfter";
    case "greaterThanOrEqual":
      return "dateOnOrAfter";
    default:
      return null;
  }
}

function optionLabelForCriterionValue(
  options: FilterHeaderOption[],
  value: WorksheetFilterValue,
): string | null {
  const valueKey = getWorksheetFilterValueKey(value);
  const option = options.find((item) =>
    item.criterion.type === "equals"
    && getWorksheetFilterValueKey(item.criterion.value) === valueKey);
  return option?.label ?? null;
}

function formatConditionDraftValue(
  criterion: WorksheetFilterLeafCriterion,
  options: FilterHeaderOption[],
  columnValueType: FilterColumnValueType,
  locale: string,
  dateOrderPreference: DateOrderPreference,
): string {
  if (!("value" in criterion)) return "";
  if (columnValueType === "date" && typeof criterion.value === "number") {
    return optionLabelForCriterionValue(options, criterion.value)
      ?? formatTemporalInput(criterion.value, "date", locale, dateOrderPreference);
  }
  return String(criterion.value);
}

function draftFromCriterion(
  criterion: WorksheetFilterCriterion | undefined,
  options: FilterHeaderOption[],
  columnValueType: FilterColumnValueType,
  locale: string,
  dateOrderPreference: DateOrderPreference,
): ConditionDraft {
  if (!criterion || !isSupportedConditionCriterion(criterion)) {
    return { ...EMPTY_CONDITION };
  }

  const dateOperator = columnValueType === "date"
    ? dateOperatorFromNumericCriterion(criterion)
    : null;

  return {
    operator: dateOperator ?? criterion.type,
    value: formatConditionDraftValue(
      criterion,
      options,
      columnValueType,
      locale,
      dateOrderPreference,
    ),
  };
}

function getInitialDraftState(
  options: FilterHeaderOption[],
  filterColorOptions: FilterHeaderColorOption[],
  columnValueType: FilterColumnValueType,
  locale: string,
  dateOrderPreference: DateOrderPreference,
  activeCriterion?: WorksheetFilterCriterion,
): FilterDraftState {
  const selectedKeys = getInitialSelection(options, activeCriterion);
  const selectedFilterColorKey = getInitialSelectedFilterColorKey(filterColorOptions, activeCriterion);

  if (selectedFilterColorKey) {
    return {
      mode: "color",
      relation: "and",
      firstCondition: { ...EMPTY_CONDITION },
      secondCondition: { ...EMPTY_CONDITION },
      selectedKeys,
      selectedFilterColorKey,
    };
  }

  if (activeCriterion?.type === "compound") {
    const firstCondition = draftFromCriterion(
      activeCriterion.criteria[0],
      options,
      columnValueType,
      locale,
      dateOrderPreference,
    );
    const secondCondition = draftFromCriterion(
      activeCriterion.criteria[1],
      options,
      columnValueType,
      locale,
      dateOrderPreference,
    );
    if (firstCondition.operator !== "chooseOne" && secondCondition.operator !== "chooseOne") {
      return {
        mode: "conditions",
        relation: activeCriterion.operator,
        firstCondition,
        secondCondition,
        selectedKeys,
        selectedFilterColorKey: "",
      };
    }
  }

  if (
    activeCriterion
    && isSupportedConditionCriterion(activeCriterion)
    && (activeCriterion.type !== "equals" || columnValueType === "date")
  ) {
    return {
      mode: "conditions",
      relation: "and",
      firstCondition: draftFromCriterion(
        activeCriterion,
        options,
        columnValueType,
        locale,
        dateOrderPreference,
      ),
      secondCondition: { ...EMPTY_CONDITION },
      selectedKeys,
      selectedFilterColorKey: "",
    };
  }

  return {
    mode: "values",
    relation: "and",
    firstCondition: { ...EMPTY_CONDITION },
    secondCondition: { ...EMPTY_CONDITION },
    selectedKeys,
    selectedFilterColorKey: "",
  };
}

function buildLeafCriterionFromCondition(
  draft: ConditionDraft,
  options: FilterHeaderOption[],
  columnValueType: FilterColumnValueType,
  locale: string,
  dateOrderPreference: DateOrderPreference,
  decimalSeparator: string,
  thousandsSeparator: string,
): WorksheetFilterLeafCriterion | null | undefined {
  if (draft.operator === "chooseOne") return null;

  if (!conditionOperatorNeedsValue(draft.operator)) {
    return { type: draft.operator as EmptyConditionOperator };
  }

  const value = resolveConditionCriterionValue(
    draft,
    options,
    columnValueType,
    locale,
    dateOrderPreference,
    decimalSeparator,
    thousandsSeparator,
  );
  if (value === undefined) return undefined;

  if (DATE_CONDITION_OPERATOR_TYPES.has(draft.operator)) {
    if (typeof value !== "number") {
      return undefined;
    }
    return {
      type: draft.operator as DateConditionOperator,
      value,
    };
  }

  if (NUMERIC_CONDITION_OPERATORS.has(draft.operator)) {
    if (typeof value !== "number") {
      return undefined;
    }
    return {
      type: draft.operator as NumericConditionOperator,
      value,
    };
  }

  return {
    type: draft.operator as TextualConditionOperator,
    value,
  };
}

function isConditionReady(draft: ConditionDraft): boolean {
  return draft.operator !== "chooseOne" && (!conditionOperatorNeedsValue(draft.operator) || draft.value.trim() !== "");
}

function buildCriterionFromConditions(
  firstCondition: ConditionDraft,
  secondCondition: ConditionDraft,
  relation: ConditionRelation,
  options: FilterHeaderOption[],
  columnValueType: FilterColumnValueType,
  locale: string,
  dateOrderPreference: DateOrderPreference,
  decimalSeparator: string,
  thousandsSeparator: string,
): WorksheetFilterCriterion | null | undefined {
  const first = buildLeafCriterionFromCondition(
    firstCondition,
    options,
    columnValueType,
    locale,
    dateOrderPreference,
    decimalSeparator,
    thousandsSeparator,
  );
  const second = buildLeafCriterionFromCondition(
    secondCondition,
    options,
    columnValueType,
    locale,
    dateOrderPreference,
    decimalSeparator,
    thousandsSeparator,
  );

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

function escapeRegExp(value: string): string {
  return value.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

function parseLocalizedNumber(
  rawValue: string,
  decimalSeparator: string,
  thousandsSeparator: string,
): number | null {
  let normalized = rawValue.trim().replace(/\u2212/g, "-");
  if (!normalized) return null;

  if (thousandsSeparator) {
    const thousandsPattern = /\s/.test(thousandsSeparator)
      ? /\s+/g
      : new RegExp(escapeRegExp(thousandsSeparator), "g");
    normalized = normalized.replace(thousandsPattern, "");
  } else {
    normalized = normalized.replace(/[\u00a0\u202f]/g, "");
  }

  if (decimalSeparator && decimalSeparator !== ".") {
    const decimalParts = normalized.split(decimalSeparator);
    if (decimalParts.length > 2) {
      return null;
    }
    normalized = decimalParts.join(".");
  }

  if (!/^[+-]?(?:\d+\.?\d*|\.\d+)$/.test(normalized)) {
    return null;
  }

  const parsed = Number(normalized);
  return Number.isFinite(parsed) ? parsed : null;
}

function getExactMatchCriterionValue(
  options: FilterHeaderOption[],
  rawValue: string,
): WorksheetFilterValue | undefined {
  const trimmed = rawValue.trim();
  if (!trimmed) return undefined;

  const exactMatches = options.filter((option) =>
    option.criterion.type === "equals" && option.label.trim() === trimmed);
  if (exactMatches.length === 1 && exactMatches[0]?.criterion.type === "equals") {
    return exactMatches[0].criterion.value;
  }

  const caseInsensitiveMatches = options.filter((option) =>
    option.criterion.type === "equals" && option.label.trim().toLowerCase() === trimmed.toLowerCase());
  if (caseInsensitiveMatches.length === 1 && caseInsensitiveMatches[0]?.criterion.type === "equals") {
    return caseInsensitiveMatches[0].criterion.value;
  }

  return undefined;
}

function resolveConditionCriterionValue(
  draft: ConditionDraft,
  options: FilterHeaderOption[],
  columnValueType: FilterColumnValueType,
  locale: string,
  dateOrderPreference: DateOrderPreference,
  decimalSeparator: string,
  thousandsSeparator: string,
): WorksheetFilterValue | undefined {
  const rawValue = draft.value.trim();
  if (rawValue === "") {
    return undefined;
  }

  const exactMatchValue = getExactMatchCriterionValue(options, rawValue);
  if (DATE_CONDITION_OPERATOR_TYPES.has(draft.operator)) {
    if (typeof exactMatchValue === "number") {
      return exactMatchValue;
    }
    const temporal = parseTemporalInput(rawValue, locale, dateOrderPreference);
    return temporal && temporal.kind !== "time"
      ? temporal.serialNumber
      : undefined;
  }

  if (NUMERIC_CONDITION_OPERATORS.has(draft.operator)) {
    if (typeof exactMatchValue === "number") {
      return exactMatchValue;
    }
    return parseLocalizedNumber(rawValue, decimalSeparator, thousandsSeparator) ?? undefined;
  }

  if (draft.operator === "equals" || draft.operator === "notEquals") {
    if (exactMatchValue !== undefined) {
      return exactMatchValue;
    }
    if (columnValueType === "number") {
      return parseLocalizedNumber(rawValue, decimalSeparator, thousandsSeparator) ?? undefined;
    }
    if (columnValueType === "boolean") {
      return resolveBooleanLiteral(rawValue) ?? undefined;
    }
  }

  return rawValue;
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
      : "border-gray-300 bg-white text-gray-800 focus:border-blue-500 focus:ring-2 focus:ring-blue-100"
  }`;
}

function isOwnedMenuTarget(target: EventTarget | null): target is HTMLElement {
  return (
    target instanceof HTMLElement
    && Boolean(target.closest(`[data-menu-owned-by="${MENU_OWNER_ID}"]`))
  );
}

function isTextEditingControl(element: HTMLElement): boolean {
  if (element instanceof HTMLTextAreaElement) return true;
  if (!(element instanceof HTMLInputElement)) return element.isContentEditable;

  return [
    "date",
    "datetime-local",
    "email",
    "month",
    "number",
    "password",
    "search",
    "tel",
    "text",
    "time",
    "url",
    "week",
  ].includes(element.type);
}

function shouldKeepNativeControlKeyHandling(element: HTMLElement | null, key: string): boolean {
  if (!element) return false;
  if (element instanceof HTMLSelectElement) {
    return key === "ArrowDown" || key === "ArrowUp" || key === "Home" || key === "End";
  }
  if (isTextEditingControl(element)) {
    return key !== "ArrowDown" && key !== "ArrowUp";
  }
  return false;
}

function clickFocusedToggleControl(element: HTMLElement | null): boolean {
  if (
    element instanceof HTMLInputElement
    && (element.type === "checkbox" || element.type === "radio")
  ) {
    element.click();
    return true;
  }

  return false;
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

function sanitizeTestIdPart(value: string): string {
  return value.replace(/[^a-zA-Z0-9_-]+/g, "-").replace(/^-+|-+$/g, "");
}

function groupColorOptions(
  options: FilterHeaderColorOption[],
): Record<WorksheetColorTarget, FilterHeaderColorOption[]> {
  return {
    bgColor: options.filter((option) => option.target === "bgColor"),
    textColor: options.filter((option) => option.target === "textColor"),
  };
}

function getColorTargetLabel(
  t: ReturnType<typeof useUiStrings>["t"],
  target: WorksheetColorTarget,
): string {
  return target === "bgColor" ? t("filterMenu.cellColor") : t("filterMenu.textColor");
}

function ColorChoiceSwatch({
  target,
  color,
}: {
  target: WorksheetColorTarget;
  color: string;
}) {
  if (target === "bgColor") {
    return (
      <span
        aria-hidden="true"
        className="h-4 min-w-[88px] flex-1 rounded-sm border border-gray-300"
        style={{ backgroundColor: color }}
      />
    );
  }

  return (
    <span className="flex min-w-[88px] flex-1 items-center justify-center rounded-sm border border-gray-300 bg-white px-2">
      <span
        aria-hidden="true"
        className="text-[14px] font-semibold leading-none"
        style={{ color }}
      >
        A
      </span>
    </span>
  );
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
      className="inline-flex h-8 items-center justify-center gap-1 whitespace-nowrap rounded-md border border-gray-300 bg-white px-2 text-[12px] font-medium text-gray-800 shadow-sm transition hover:bg-gray-50"
      onClick={onClick}
    >
      {icon}
      <span>{label}</span>
    </button>
  );
}

function ColorFieldTrigger({
  valueLabel,
  disabled,
}: {
  valueLabel: string;
  disabled?: boolean;
}) {
  return (
    <span
      className={`${fieldBaseClasses(disabled)} flex items-center justify-between gap-2 px-2 ${
        disabled ? "" : "cursor-pointer"
      }`.trim()}
    >
      <span className="min-w-0 flex-1 truncate whitespace-nowrap">{valueLabel}</span>
      <ChevronDownIcon />
    </span>
  );
}

function ColorTargetRow({
  label,
  selected = false,
  disabled = false,
}: {
  label: string;
  selected?: boolean;
  disabled?: boolean;
}) {
  return (
    <span className="flex w-full items-center gap-1.5 whitespace-nowrap">
      {selected ? (
        <span className="flex h-4 w-4 items-center justify-center text-blue-600">
          <CheckIcon />
        </span>
      ) : null}
      <span className="min-w-0 flex-1 overflow-hidden text-ellipsis">{label}</span>
      <ChevronRightIcon className={disabled ? "text-gray-300" : "text-gray-400"} />
    </span>
  );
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
  const locale = useSpreadsheetStore((s) => s.locale);
  const dateOrderPreference = useSpreadsheetStore((s) => s.dateOrderPreference);
  const decimalSeparator = useSpreadsheetStore((s) => s.decimalSeparator);
  const thousandsSeparator = useSpreadsheetStore((s) => s.thousandsSeparator);
  const rootRef = useRef<HTMLDivElement>(null);
  const searchInputRef = useRef<HTMLInputElement>(null);
  const selectAllRef = useRef<HTMLInputElement>(null);
  const valueListId = useId();
  const initialDraftState = useMemo(
    () => getInitialDraftState(
      options,
      filterColorOptions,
      columnValueType,
      locale,
      dateOrderPreference,
      activeCriterion,
    ),
    [activeCriterion, columnValueType, dateOrderPreference, filterColorOptions, locale, options],
  );
  const [position, setPosition] = useState({ left: x, top: y });
  const [search, setSearch] = useState("");
  const [autoApply, setAutoApply] = useState(true);
  const [mode, setMode] = useState<DraftMode>(initialDraftState.mode);
  const [relation, setRelation] = useState<ConditionRelation>(initialDraftState.relation);
  const [selectedKeys, setSelectedKeys] = useState<Set<string>>(new Set(initialDraftState.selectedKeys));
  const [firstCondition, setFirstCondition] = useState<ConditionDraft>(initialDraftState.firstCondition);
  const [secondCondition, setSecondCondition] = useState<ConditionDraft>(initialDraftState.secondCondition);
  const [selectedFilterColorKey, setSelectedFilterColorKey] = useState(initialDraftState.selectedFilterColorKey);
  const [menuDismissTick, setMenuDismissTick] = useState(0);
  const deferredSearch = useDeferredValue(search.trim().toLowerCase());
  const conditionOperators = useMemo(() => getConditionOperators(columnValueType), [columnValueType]);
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
      if (!isOwnedMenuTarget(event.target)) return;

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

  const draftCriterion = useMemo(() => (
    mode === "values"
      ? buildCriterionFromSelection(options, selectedKeys)
      : mode === "conditions"
        ? buildCriterionFromConditions(
            firstCondition,
            secondCondition,
            relation,
            options,
            columnValueType,
            locale,
            dateOrderPreference,
            decimalSeparator,
            thousandsSeparator,
          )
        : buildCriterionFromSelectedColor(filterColorOptions, selectedFilterColorKey)
  ), [
    columnValueType,
    dateOrderPreference,
    decimalSeparator,
    filterColorOptions,
    firstCondition,
    locale,
    mode,
    options,
    relation,
    secondCondition,
    selectedFilterColorKey,
    selectedKeys,
    thousandsSeparator,
  ]);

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
  const sortColorGroups = useMemo(() => groupColorOptions(sortColorOptions), [sortColorOptions]);
  const filterColorGroups = useMemo(() => groupColorOptions(filterColorOptions), [filterColorOptions]);
  const selectedFilterColorOption = useMemo(
    () => filterColorOptions.find((option) => option.key === selectedFilterColorKey),
    [filterColorOptions, selectedFilterColorKey],
  );
  const selectedSortColorOption = useMemo(
    () => activeSort?.kind === "color"
      ? sortColorOptions.find((option) =>
          option.target === activeSort.target
          && option.color.toLowerCase() === (activeSort.color ?? "").toLowerCase())
      : undefined,
    [activeSort, sortColorOptions],
  );
  const appliedFilterColorTarget = activeCriterion?.type === "color"
    ? activeCriterion.target
    : undefined;
  const appliedSortColorTarget = activeSort?.kind === "color"
    ? activeSort.target
    : undefined;
  const displayFilterColorTarget = selectedFilterColorOption?.target ?? appliedFilterColorTarget;
  const displaySortColorTarget = selectedSortColorOption?.target ?? appliedSortColorTarget;
  const filterColorTriggerLabel = displayFilterColorTarget
    ? getColorTargetLabel(t, displayFilterColorTarget)
    : t("common.none");
  const sortColorTriggerLabel = displaySortColorTarget
    ? getColorTargetLabel(t, displaySortColorTarget)
    : t("common.none");
  const sortColorTriggerDisabled = sortColorOptions.length === 0;
  const filterColorTriggerDisabled = filterColorOptions.length === 0 && !displayFilterColorTarget;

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
    setSelectedFilterColorKey("");
  }

  function switchToConditionsMode() {
    setMode("conditions");
    setSelectedKeys(buildDefaultSelection(options));
    setSelectedFilterColorKey("");
  }

  function switchToColorMode(nextSelectedFilterColorKey: string) {
    setMode("color");
    resetConditionDrafts();
    setSelectedKeys(buildDefaultSelection(options));
    setSelectedFilterColorKey(nextSelectedFilterColorKey);
  }

  function updateCondition(index: 0 | 1, nextDraft: ConditionDraft) {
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
        <section className="space-y-2">
          <SectionLabel>{t("filterMenu.sortSection")}</SectionLabel>
          <div className="grid grid-cols-2 gap-2">
            <SortButton
              testId="filter-header-menu-sort-ascending"
              icon={<SortAscendingIcon />}
              label={t("filterMenu.sortAscending")}
              onClick={() => {
                if (onSortAscending()) {
                  closeAndRestoreFocus();
                }
              }}
            />
            <SortButton
              testId="filter-header-menu-sort-descending"
              icon={<SortDescendingIcon />}
              label={t("filterMenu.sortDescending")}
              onClick={() => {
                if (onSortDescending()) {
                  closeAndRestoreFocus();
                }
              }}
            />
          </div>
          <div className="grid grid-cols-[78px_minmax(0,1fr)] items-center gap-2">
            <label className="text-[11px] font-medium text-gray-700">{t("filterMenu.byColor")}</label>
            <MenuSubmenu
              ownerId={MENU_OWNER_ID}
              triggerTestId="filter-header-menu-sort-color"
              menuTestId="filter-header-menu-sort-color-menu"
              menuLabel={t("filterMenu.sortColorChoices")}
              disabled={sortColorTriggerDisabled}
              placement="bottom"
              width={168}
              closeSignal={menuDismissTick}
              triggerClassName="w-full text-left"
              menuClassName="fixed z-[73] rounded-md border border-gray-300 bg-white p-1 shadow-[0_10px_32px_rgba(15,23,42,0.18)]"
              triggerContent={(
                <ColorFieldTrigger
                  valueLabel={sortColorTriggerLabel}
                  disabled={sortColorTriggerDisabled}
                />
              )}
            >
              <>
                {(["bgColor", "textColor"] as const).map((target) => (
                  <MenuSubmenu
                    key={target}
                    ownerId={MENU_OWNER_ID}
                    triggerTestId={`filter-header-menu-sort-color-target-${target}`}
                    menuTestId={`filter-header-menu-sort-color-target-${target}-menu`}
                    menuLabel={target === "bgColor" ? t("filterMenu.cellColorChoices") : t("filterMenu.textColorChoices")}
                    disabled={sortColorGroups[target].length === 0}
                    width={136}
                    triggerRole="menuitem"
                    closeSignal={`${selectedSortColorOption?.key ?? ""}:${menuDismissTick}`}
                    triggerClassName={`flex w-full items-center rounded px-2 py-1.5 text-left text-[13px] ${
                      sortColorGroups[target].length === 0
                        ? "cursor-not-allowed text-gray-400"
                        : "text-gray-700 hover:bg-gray-100"
                    } whitespace-nowrap`}
                    menuClassName="fixed z-[74] rounded-md border border-gray-300 bg-white p-1 shadow-[0_10px_32px_rgba(15,23,42,0.18)]"
                    triggerContent={(
                      <ColorTargetRow
                        label={getColorTargetLabel(t, target)}
                        selected={displaySortColorTarget === target}
                        disabled={sortColorGroups[target].length === 0}
                      />
                    )}
                  >
                    {({ close }) => (
                      <>
                        {sortColorGroups[target].map((option) => {
                          const colorId = sanitizeTestIdPart(option.color);
                          return (
                            <button
                              key={option.key}
                              type="button"
                              data-testid={`filter-header-menu-sort-color-option-${target}-${colorId}`}
                              role="menuitemradio"
                              aria-checked={selectedSortColorOption?.key === option.key}
                              className={`flex w-full items-center whitespace-nowrap rounded px-2 py-1.5 text-left text-[13px] ${
                                selectedSortColorOption?.key === option.key
                                  ? "bg-gray-100 text-gray-800"
                                  : "text-gray-700 hover:bg-gray-100"
                              }`}
                              aria-label={t("filterMenu.sortByColorOption", {
                                kind: getColorTargetLabel(t, target).toLowerCase(),
                                color: option.color.toUpperCase(),
                              })}
                              onClick={() => {
                                if (onSortByColor(target, option.color)) {
                                  close();
                                  closeAndRestoreFocus();
                                }
                              }}
                            >
                              {selectedSortColorOption?.key === option.key ? (
                                <span className="mr-1.5 flex h-4 w-4 items-center justify-center text-blue-600">
                                  <CheckIcon />
                                </span>
                              ) : null}
                              <ColorChoiceSwatch target={target} color={option.color} />
                              <span className="sr-only">{option.color.toUpperCase()}</span>
                            </button>
                          );
                        })}
                      </>
                    )}
                  </MenuSubmenu>
                ))}
              </>
            </MenuSubmenu>
          </div>
        </section>

        <div className="my-3 h-px bg-gray-200" />

        <section className="space-y-2.5">
          <SectionLabel>{t("filterMenu.filterSection")}</SectionLabel>

          <div className="grid grid-cols-[78px_minmax(0,1fr)] items-center gap-2">
            <label className="text-[11px] font-medium text-gray-700">{t("filterMenu.byColor")}</label>
            <MenuSubmenu
              ownerId={MENU_OWNER_ID}
              triggerTestId="filter-header-menu-filter-color"
              menuTestId="filter-header-menu-filter-color-menu"
              menuLabel={t("filterMenu.filterColorChoices")}
              disabled={filterColorTriggerDisabled}
              placement="bottom"
              width={168}
              closeSignal={`${selectedFilterColorKey}:${menuDismissTick}`}
              triggerClassName="w-full text-left"
              menuClassName="fixed z-[73] rounded-md border border-gray-300 bg-white p-1 shadow-[0_10px_32px_rgba(15,23,42,0.18)]"
              triggerContent={(
                <ColorFieldTrigger
                  valueLabel={filterColorTriggerLabel}
                  disabled={filterColorTriggerDisabled}
                />
              )}
            >
              <>
                {(["bgColor", "textColor"] as const).map((target) => (
                  <MenuSubmenu
                    key={target}
                    ownerId={MENU_OWNER_ID}
                    triggerTestId={`filter-header-menu-filter-color-target-${target}`}
                    menuTestId={`filter-header-menu-filter-color-target-${target}-menu`}
                    menuLabel={target === "bgColor" ? t("filterMenu.cellColorChoices") : t("filterMenu.textColorChoices")}
                    disabled={filterColorGroups[target].length === 0}
                    width={136}
                    triggerRole="menuitem"
                    closeSignal={`${selectedFilterColorKey}:${menuDismissTick}`}
                    triggerClassName={`flex w-full items-center rounded px-2 py-1.5 text-left text-[13px] ${
                      filterColorGroups[target].length === 0
                        ? "cursor-not-allowed text-gray-400"
                        : displayFilterColorTarget === target
                          ? "bg-gray-100 text-gray-800"
                          : "text-gray-700 hover:bg-gray-100"
                    } whitespace-nowrap`}
                    menuClassName="fixed z-[74] rounded-md border border-gray-300 bg-white p-1 shadow-[0_10px_32px_rgba(15,23,42,0.18)]"
                    triggerContent={(
                      <ColorTargetRow
                        label={getColorTargetLabel(t, target)}
                        selected={displayFilterColorTarget === target}
                        disabled={filterColorGroups[target].length === 0}
                      />
                    )}
                  >
                    {({ close }) => (
                      <>
                        {filterColorGroups[target].map((option) => {
                          const colorId = sanitizeTestIdPart(option.color);
                          const selected = selectedFilterColorKey === option.key;
                          return (
                            <button
                              key={option.key}
                              type="button"
                              data-testid={`filter-header-menu-filter-color-option-${target}-${colorId}`}
                              role="menuitemradio"
                              aria-checked={selected}
                              className={`flex w-full items-center whitespace-nowrap rounded px-2 py-1.5 text-left text-[13px] ${
                                selected
                                  ? "bg-gray-100 text-gray-800"
                                  : "text-gray-700 hover:bg-gray-100"
                              }`}
                              aria-label={t("filterMenu.filterByColorOption", {
                                kind: getColorTargetLabel(t, target).toLowerCase(),
                                color: option.color.toUpperCase(),
                              })}
                              onClick={() => {
                                switchToColorMode(option.key);
                                close();
                              }}
                            >
                              {selected ? (
                                <span className="mr-1.5 flex h-4 w-4 items-center justify-center text-blue-600">
                                  <CheckIcon />
                                </span>
                              ) : null}
                              <ColorChoiceSwatch target={target} color={option.color} />
                              <span className="sr-only">{option.color.toUpperCase()}</span>
                            </button>
                          );
                        })}
                      </>
                    )}
                  </MenuSubmenu>
                ))}
              </>
            </MenuSubmenu>
          </div>

          <div className="grid grid-cols-[minmax(0,1fr)_minmax(0,1fr)] gap-2">
            <MenuSelect
              data-testid="filter-header-menu-condition-0-operator"
              aria-label={t("filterMenu.operatorLabel", { label: columnLabel })}
              value={firstCondition.operator}
              onChange={(event) => {
                const nextOperator = event.target.value as ConditionOperatorKey;
                updateCondition(0, {
                  operator: nextOperator,
                  value: conditionOperatorNeedsValue(nextOperator) ? firstCondition.value : "",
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
                    ? getDefaultConditionValueOperator(columnValueType)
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
                    const nextOperator = event.target.value as ConditionOperatorKey;
                    updateCondition(1, {
                      operator: nextOperator,
                      value: conditionOperatorNeedsValue(nextOperator) ? secondCondition.value : "",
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
                        ? getDefaultConditionValueOperator(columnValueType)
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
                setSelectedKeys(buildDefaultSelection(options));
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
