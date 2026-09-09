import type { RectBounds } from "@msheet/core/bounds";
import {
  formatTemporalInput,
  parseTemporalInput,
  type DateOrderPreference,
} from "@msheet/core/temporal";
import type {
  CellData,
  WorksheetColorTarget,
  WorksheetFilterCriterion,
  WorksheetFilterTarget,
  WorksheetFilterLeafCriterion,
  WorksheetFilterSort,
  WorksheetFilterValue,
} from "@msheet/core/types";
import type { WorkbookReadView } from "@msheet/workbook";
import {
  getWorksheetFilterCriterionKey,
  getWorksheetFilterValueKey,
  worksheetFilterCriteriaEqual,
} from "@msheet/core/worksheet-filters";
import { resolveBooleanLiteral } from "@msheet/formula/localization";

export type FilterColumnValueType = "text" | "number" | "date" | "boolean";

export type FilterCellDisplayResolver = (
  cell: WorkbookReadView<CellData> | undefined,
) => string;

export interface FilterHeaderColumnModel {
  col: number;
  headerLabel: string;
  filtered: boolean;
  sorted: boolean;
  sort?: WorksheetFilterSort;
}

export interface FilterHeaderModel {
  target: WorksheetFilterTarget;
  bounds: RectBounds;
  columns: FilterHeaderColumnModel[];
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

export interface FilterHeaderMenuBaseModel {
  target: WorksheetFilterTarget;
  col: number;
  options: FilterHeaderOption[];
  sortColorOptions: FilterHeaderColorOption[];
  filterColorOptions: FilterHeaderColorOption[];
  columnValueType: FilterColumnValueType;
  activeCriterion?: WorksheetFilterCriterion;
  activeSort?: WorksheetFilterSort;
}

export type FilterMenuMode = "values" | "conditions" | "color";
export type FilterMenuConditionRelation = "and" | "or";
export type FilterMenuConditionOperatorKey =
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
export type FilterMenuConditionOperator = Exclude<FilterMenuConditionOperatorKey, "chooseOne">;

export interface FilterMenuConditionDraft {
  operator: FilterMenuConditionOperatorKey;
  value: string;
}

export interface FilterMenuDraftInput {
  mode: FilterMenuMode;
  relation: FilterMenuConditionRelation;
  firstCondition: FilterMenuConditionDraft;
  secondCondition: FilterMenuConditionDraft;
  selectedKeys: ReadonlySet<string>;
  selectedFilterColorKey: string;
}

export interface FilterMenuDraftState extends Omit<FilterMenuDraftInput, "selectedKeys"> {
  selectedKeys: Set<string>;
}

export interface FilterMenuConditionOperatorModel {
  operator: FilterMenuConditionOperator;
  needsValue: boolean;
}

export interface FilterHeaderMenuDraftModel {
  areCriteriaEqual: (
    left: WorksheetFilterCriterion | null | undefined,
    right: WorksheetFilterCriterion | null | undefined,
  ) => boolean;
  buildCriterion: (
    draftInput: FilterMenuDraftInput,
  ) => WorksheetFilterCriterion | null | undefined;
  conditionOperators: FilterMenuConditionOperatorModel[];
  defaultConditionValueOperator: FilterMenuConditionOperator;
  defaultSelectedKeys: Set<string>;
  initialDraftState: FilterMenuDraftState;
}

export type FilterHeaderMenuCommand =
  | {
      kind: "clearFilterColumn";
      filterTarget: WorksheetFilterTarget;
      col: number;
    }
  | {
      kind: "setFilterCriterion";
      filterTarget: WorksheetFilterTarget;
      col: number;
      criterion: WorksheetFilterCriterion;
    }
  | {
      kind: "sortByColumn";
      filterTarget: WorksheetFilterTarget;
      col: number;
      order: "asc" | "desc";
    }
  | {
      kind: "sortByColor";
      filterTarget: WorksheetFilterTarget;
      col: number;
      colorTarget: WorksheetColorTarget;
      color?: string;
    };

export interface FilterHeaderMenuCommandModel {
  clearFilter: FilterHeaderMenuCommand;
  createApplyCriterionCommand: (
    criterion: WorksheetFilterCriterion | null,
  ) => FilterHeaderMenuCommand;
  createSortByColorCommand: (
    target: WorksheetColorTarget,
    color?: string,
  ) => FilterHeaderMenuCommand;
  sortAscending: FilterHeaderMenuCommand;
  sortDescending: FilterHeaderMenuCommand;
}

export interface FilterHeaderMenuModel extends FilterHeaderMenuBaseModel {
  commands: FilterHeaderMenuCommandModel;
  draft: FilterHeaderMenuDraftModel;
}

type EmptyFilterMenuConditionOperator = Extract<FilterMenuConditionOperatorKey, "blank" | "nonBlank">;
type NumericFilterMenuConditionOperator = Extract<
  FilterMenuConditionOperatorKey,
  "greaterThan" | "greaterThanOrEqual" | "lessThan" | "lessThanOrEqual"
>;
type DateFilterMenuConditionOperator = Extract<
  FilterMenuConditionOperatorKey,
  "dateEquals" | "dateNotEquals" | "dateBefore" | "dateOnOrBefore" | "dateAfter" | "dateOnOrAfter"
>;
type TextualFilterMenuConditionOperator = Exclude<
  FilterMenuConditionOperator,
  EmptyFilterMenuConditionOperator | NumericFilterMenuConditionOperator | DateFilterMenuConditionOperator
>;

const EMPTY_FILTER_MENU_CONDITION: FilterMenuConditionDraft = { operator: "chooseOne", value: "" };
const TEXT_FILTER_MENU_CONDITION_OPERATORS: FilterMenuConditionOperator[] = [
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
const NUMBER_FILTER_MENU_CONDITION_OPERATORS: FilterMenuConditionOperator[] = [
  "equals",
  "notEquals",
  "greaterThan",
  "greaterThanOrEqual",
  "lessThan",
  "lessThanOrEqual",
  "blank",
  "nonBlank",
];
const DATE_FILTER_MENU_CONDITION_OPERATORS: FilterMenuConditionOperator[] = [
  "dateEquals",
  "dateNotEquals",
  "dateAfter",
  "dateOnOrAfter",
  "dateBefore",
  "dateOnOrBefore",
  "blank",
  "nonBlank",
];
const BOOLEAN_FILTER_MENU_CONDITION_OPERATORS: FilterMenuConditionOperator[] = [
  "equals",
  "notEquals",
  "blank",
  "nonBlank",
];
const VALUELESS_FILTER_MENU_CONDITION_OPERATORS = new Set<FilterMenuConditionOperatorKey>(["blank", "nonBlank"]);
const NUMERIC_FILTER_MENU_CONDITION_OPERATORS = new Set<FilterMenuConditionOperatorKey>([
  "greaterThan",
  "greaterThanOrEqual",
  "lessThan",
  "lessThanOrEqual",
]);
const DATE_FILTER_MENU_CONDITION_OPERATOR_TYPES = new Set<FilterMenuConditionOperatorKey>([
  "dateEquals",
  "dateNotEquals",
  "dateBefore",
  "dateOnOrBefore",
  "dateAfter",
  "dateOnOrAfter",
]);
const SUPPORTED_FILTER_MENU_CONDITION_TYPES = new Set<FilterMenuConditionOperatorKey>([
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

export function getFilterMenuConditionOperators(columnValueType: FilterColumnValueType): FilterMenuConditionOperator[] {
  switch (columnValueType) {
    case "number":
      return [...NUMBER_FILTER_MENU_CONDITION_OPERATORS];
    case "date":
      return [...DATE_FILTER_MENU_CONDITION_OPERATORS];
    case "boolean":
      return [...BOOLEAN_FILTER_MENU_CONDITION_OPERATORS];
    default:
      return [...TEXT_FILTER_MENU_CONDITION_OPERATORS];
  }
}

export function filterMenuConditionOperatorNeedsValue(operator: FilterMenuConditionOperatorKey): boolean {
  return operator !== "chooseOne" && !VALUELESS_FILTER_MENU_CONDITION_OPERATORS.has(operator);
}

export function getDefaultFilterMenuConditionValueOperator(columnValueType: FilterColumnValueType): FilterMenuConditionOperator {
  return columnValueType === "date" ? "dateEquals" : "equals";
}

export function buildDefaultFilterMenuSelection(options: FilterHeaderOption[]): Set<string> {
  return new Set(options.map((option) => option.key));
}

function getInitialFilterMenuSelection(
  options: FilterHeaderOption[],
  activeCriterion?: WorksheetFilterCriterion,
): Set<string> {
  if (!activeCriterion) return buildDefaultFilterMenuSelection(options);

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
      return buildDefaultFilterMenuSelection(options);
  }
}

function buildFilterMenuCriterionFromSelection(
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

function getInitialSelectedFilterMenuColorKey(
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

function buildFilterMenuCriterionFromSelectedColor(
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

function isSupportedFilterMenuConditionCriterion(
  criterion: WorksheetFilterCriterion,
): criterion is Extract<
  WorksheetFilterLeafCriterion,
  { type: Exclude<FilterMenuConditionOperatorKey, "chooseOne"> }
> {
  return SUPPORTED_FILTER_MENU_CONDITION_TYPES.has(criterion.type as FilterMenuConditionOperatorKey);
}

function dateOperatorFromNumericFilterMenuCriterion(
  criterion: WorksheetFilterLeafCriterion,
): DateFilterMenuConditionOperator | null {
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

function optionLabelForFilterMenuCriterionValue(
  options: FilterHeaderOption[],
  value: WorksheetFilterValue,
): string | null {
  const valueKey = getWorksheetFilterValueKey(value);
  const option = options.find((item) =>
    item.criterion.type === "equals"
    && getWorksheetFilterValueKey(item.criterion.value) === valueKey);
  return option?.label ?? null;
}

function formatFilterMenuConditionDraftValue(
  criterion: WorksheetFilterLeafCriterion,
  options: FilterHeaderOption[],
  columnValueType: FilterColumnValueType,
  locale: string | undefined,
  dateOrderPreference: DateOrderPreference,
  decimalSeparator: string,
): string {
  if (!("value" in criterion)) return "";
  if (columnValueType === "date" && typeof criterion.value === "number") {
    return optionLabelForFilterMenuCriterionValue(options, criterion.value)
      ?? formatTemporalInput(criterion.value, "date", locale, dateOrderPreference);
  }
  if (columnValueType === "number" && typeof criterion.value === "number") {
    return optionLabelForFilterMenuCriterionValue(options, criterion.value)
      ?? formatFilterMenuNumericDraftValue(criterion.value, decimalSeparator);
  }
  return String(criterion.value);
}

function formatFilterMenuNumericDraftValue(value: number, decimalSeparator: string): string {
  const raw = String(value);
  if (!decimalSeparator || decimalSeparator === ".") return raw;
  return raw.replace(".", decimalSeparator);
}

function filterMenuConditionDraftFromCriterion(
  criterion: WorksheetFilterCriterion | undefined,
  options: FilterHeaderOption[],
  columnValueType: FilterColumnValueType,
  locale: string | undefined,
  dateOrderPreference: DateOrderPreference,
  decimalSeparator: string,
): FilterMenuConditionDraft {
  if (!criterion || !isSupportedFilterMenuConditionCriterion(criterion)) {
    return { ...EMPTY_FILTER_MENU_CONDITION };
  }

  const dateOperator = columnValueType === "date"
    ? dateOperatorFromNumericFilterMenuCriterion(criterion)
    : null;

  return {
    operator: dateOperator ?? criterion.type,
    value: formatFilterMenuConditionDraftValue(
      criterion,
      options,
      columnValueType,
      locale,
      dateOrderPreference,
      decimalSeparator,
    ),
  };
}

export function getInitialFilterMenuDraftState(
  options: FilterHeaderOption[],
  filterColorOptions: FilterHeaderColorOption[],
  columnValueType: FilterColumnValueType,
  locale: string | undefined,
  dateOrderPreference: DateOrderPreference,
  activeCriterion?: WorksheetFilterCriterion,
  decimalSeparator = "",
): FilterMenuDraftState {
  const selectedKeys = getInitialFilterMenuSelection(options, activeCriterion);
  const selectedFilterColorKey = getInitialSelectedFilterMenuColorKey(filterColorOptions, activeCriterion);

  if (selectedFilterColorKey) {
    return {
      mode: "color",
      relation: "and",
      firstCondition: { ...EMPTY_FILTER_MENU_CONDITION },
      secondCondition: { ...EMPTY_FILTER_MENU_CONDITION },
      selectedKeys,
      selectedFilterColorKey,
    };
  }

  if (activeCriterion?.type === "compound") {
    const firstCondition = filterMenuConditionDraftFromCriterion(
      activeCriterion.criteria[0],
      options,
      columnValueType,
      locale,
      dateOrderPreference,
      decimalSeparator,
    );
    const secondCondition = filterMenuConditionDraftFromCriterion(
      activeCriterion.criteria[1],
      options,
      columnValueType,
      locale,
      dateOrderPreference,
      decimalSeparator,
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
    && isSupportedFilterMenuConditionCriterion(activeCriterion)
    && (activeCriterion.type !== "equals" || columnValueType === "date")
  ) {
    return {
      mode: "conditions",
      relation: "and",
      firstCondition: filterMenuConditionDraftFromCriterion(
        activeCriterion,
        options,
        columnValueType,
        locale,
        dateOrderPreference,
        decimalSeparator,
      ),
      secondCondition: { ...EMPTY_FILTER_MENU_CONDITION },
      selectedKeys,
      selectedFilterColorKey: "",
    };
  }

  return {
    mode: "values",
    relation: "and",
    firstCondition: { ...EMPTY_FILTER_MENU_CONDITION },
    secondCondition: { ...EMPTY_FILTER_MENU_CONDITION },
    selectedKeys,
    selectedFilterColorKey: "",
  };
}

function escapeFilterMenuRegExp(value: string): string {
  return value.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

function parseFilterMenuLocalizedNumber(
  rawValue: string,
  decimalSeparator: string,
  thousandsSeparator: string,
): number | null {
  let normalized = rawValue.trim().replace(/\u2212/g, "-");
  if (!normalized) return null;

  if (thousandsSeparator) {
    const thousandsPattern = /\s/.test(thousandsSeparator)
      ? /\s+/g
      : new RegExp(escapeFilterMenuRegExp(thousandsSeparator), "g");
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

function getExactFilterMenuCriterionValue(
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

function resolveFilterMenuConditionCriterionValue(
  draft: FilterMenuConditionDraft,
  options: FilterHeaderOption[],
  columnValueType: FilterColumnValueType,
  locale: string | undefined,
  dateOrderPreference: DateOrderPreference,
  decimalSeparator: string,
  thousandsSeparator: string,
): WorksheetFilterValue | undefined {
  const rawValue = draft.value.trim();
  if (rawValue === "") {
    return undefined;
  }

  const exactMatchValue = getExactFilterMenuCriterionValue(options, rawValue);
  if (DATE_FILTER_MENU_CONDITION_OPERATOR_TYPES.has(draft.operator)) {
    if (typeof exactMatchValue === "number") {
      return exactMatchValue;
    }
    const temporal = parseTemporalInput(rawValue, locale, dateOrderPreference);
    return temporal && temporal.kind !== "time"
      ? temporal.serialNumber
      : undefined;
  }

  if (NUMERIC_FILTER_MENU_CONDITION_OPERATORS.has(draft.operator)) {
    if (typeof exactMatchValue === "number") {
      return exactMatchValue;
    }
    return parseFilterMenuLocalizedNumber(rawValue, decimalSeparator, thousandsSeparator) ?? undefined;
  }

  if (draft.operator === "equals" || draft.operator === "notEquals") {
    if (exactMatchValue !== undefined) {
      return exactMatchValue;
    }
    if (columnValueType === "number") {
      return parseFilterMenuLocalizedNumber(rawValue, decimalSeparator, thousandsSeparator) ?? undefined;
    }
    if (columnValueType === "boolean") {
      return resolveBooleanLiteral(rawValue) ?? undefined;
    }
  }

  return rawValue;
}

function buildLeafFilterMenuCriterionFromCondition(
  draft: FilterMenuConditionDraft,
  options: FilterHeaderOption[],
  columnValueType: FilterColumnValueType,
  locale: string | undefined,
  dateOrderPreference: DateOrderPreference,
  decimalSeparator: string,
  thousandsSeparator: string,
): WorksheetFilterLeafCriterion | null | undefined {
  if (draft.operator === "chooseOne") return null;

  if (!filterMenuConditionOperatorNeedsValue(draft.operator)) {
    return { type: draft.operator as EmptyFilterMenuConditionOperator };
  }

  const value = resolveFilterMenuConditionCriterionValue(
    draft,
    options,
    columnValueType,
    locale,
    dateOrderPreference,
    decimalSeparator,
    thousandsSeparator,
  );
  if (value === undefined) return undefined;

  if (DATE_FILTER_MENU_CONDITION_OPERATOR_TYPES.has(draft.operator)) {
    if (typeof value !== "number") {
      return undefined;
    }
    return {
      type: draft.operator as DateFilterMenuConditionOperator,
      value,
    };
  }

  if (NUMERIC_FILTER_MENU_CONDITION_OPERATORS.has(draft.operator)) {
    if (typeof value !== "number") {
      return undefined;
    }
    return {
      type: draft.operator as NumericFilterMenuConditionOperator,
      value,
    };
  }

  return {
    type: draft.operator as TextualFilterMenuConditionOperator,
    value,
  };
}

export function isFilterMenuConditionReady(draft: FilterMenuConditionDraft): boolean {
  return draft.operator !== "chooseOne" && (!filterMenuConditionOperatorNeedsValue(draft.operator) || draft.value.trim() !== "");
}

function buildFilterMenuCriterionFromConditions(
  firstCondition: FilterMenuConditionDraft,
  secondCondition: FilterMenuConditionDraft,
  relation: FilterMenuConditionRelation,
  options: FilterHeaderOption[],
  columnValueType: FilterColumnValueType,
  locale: string | undefined,
  dateOrderPreference: DateOrderPreference,
  decimalSeparator: string,
  thousandsSeparator: string,
): WorksheetFilterCriterion | null | undefined {
  const first = buildLeafFilterMenuCriterionFromCondition(
    firstCondition,
    options,
    columnValueType,
    locale,
    dateOrderPreference,
    decimalSeparator,
    thousandsSeparator,
  );
  const second = buildLeafFilterMenuCriterionFromCondition(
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

export function buildFilterMenuCriterionFromDraft(
  draft: FilterMenuDraftInput,
  options: FilterHeaderOption[],
  filterColorOptions: FilterHeaderColorOption[],
  columnValueType: FilterColumnValueType,
  locale: string | undefined,
  dateOrderPreference: DateOrderPreference,
  decimalSeparator: string,
  thousandsSeparator: string,
): WorksheetFilterCriterion | null | undefined {
  if (draft.mode === "values") {
    return buildFilterMenuCriterionFromSelection(options, draft.selectedKeys);
  }
  if (draft.mode === "conditions") {
    return buildFilterMenuCriterionFromConditions(
      draft.firstCondition,
      draft.secondCondition,
      draft.relation,
      options,
      columnValueType,
      locale,
      dateOrderPreference,
      decimalSeparator,
      thousandsSeparator,
    );
  }
  return buildFilterMenuCriterionFromSelectedColor(filterColorOptions, draft.selectedFilterColorKey);
}

export function areFilterCriteriaEqual(
  left: WorksheetFilterCriterion | null | undefined,
  right: WorksheetFilterCriterion | null | undefined,
): boolean {
  return worksheetFilterCriteriaEqual(left ?? undefined, right ?? undefined);
}

export function inferFilterTypeFromCriterion(
  criterion: WorksheetFilterCriterion | undefined,
): FilterColumnValueType | null {
  if (!criterion) return null;

  switch (criterion.type) {
    case "dateEquals":
    case "dateNotEquals":
    case "dateBefore":
    case "dateOnOrBefore":
    case "dateAfter":
    case "dateOnOrAfter":
      return "date";
    case "greaterThan":
    case "greaterThanOrEqual":
    case "lessThan":
    case "lessThanOrEqual":
      return "number";
    case "equals":
    case "notEquals":
      if (typeof criterion.value === "number") return "number";
      if (typeof criterion.value === "boolean") return "boolean";
      return "text";
    case "oneOf": {
      if (criterion.values.length === 0) return null;
      const valueKinds = new Set(criterion.values.map((value) => typeof value));
      if (valueKinds.size !== 1) return "text";
      if (valueKinds.has("number")) return "number";
      if (valueKinds.has("boolean")) return "boolean";
      return "text";
    }
    case "compound": {
      const childTypes = criterion.criteria
        .map((child) => inferFilterTypeFromCriterion(child))
        .filter((value): value is FilterColumnValueType => value !== null);
      if (childTypes.length === 0) return null;
      if (childTypes.every((type) => type === "date")) return "date";
      if (childTypes.every((type) => type === "number")) return "number";
      if (childTypes.every((type) => type === "boolean")) return "boolean";
      return "text";
    }
    case "blank":
    case "nonBlank":
    case "color":
      return null;
    case "beginsWith":
    case "notBeginsWith":
    case "endsWith":
    case "notEndsWith":
    case "contains":
    case "notContains":
      return "text";
  }
}
