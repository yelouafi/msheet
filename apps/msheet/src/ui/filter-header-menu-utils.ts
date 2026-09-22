import type {
  FilterHeaderColorOption,
  FilterMenuConditionDraft,
  FilterMenuConditionOperator,
  WorksheetColorTarget,
} from "./spreadsheet-ui-session";
import type { UiMessageKey } from "./ui-messages";

type UiTranslator = (
  key: UiMessageKey,
  values?: Record<string, string | number>,
) => string;

export const EMPTY_CONDITION: FilterMenuConditionDraft = { operator: "chooseOne", value: "" };

// Most operators share their translation key; list only the exceptions.
type DirectConditionOperator = "equals" | "beginsWith" | "endsWith" | "contains" | "blank" | "nonBlank"
  | "greaterThan" | "greaterThanOrEqual" | "lessThan" | "lessThanOrEqual";
const CONDITION_OPERATOR_LABELS = {
  notEquals: "doesNotEqual",
  dateEquals: "onDate",
  dateNotEquals: "notOnDate",
  dateBefore: "beforeDate",
  dateOnOrBefore: "onOrBeforeDate",
  dateAfter: "afterDate",
  dateOnOrAfter: "onOrAfterDate",
  notBeginsWith: "doesNotBeginWith",
  notEndsWith: "doesNotEndWith",
  notContains: "doesNotContain",
} as const satisfies Record<Exclude<FilterMenuConditionOperator, DirectConditionOperator>, string>;

export function getConditionOperatorLabel(t: UiTranslator, operator: FilterMenuConditionOperator): string {
  return t(`filterMenu.${CONDITION_OPERATOR_LABELS[operator as keyof typeof CONDITION_OPERATOR_LABELS] ?? operator as DirectConditionOperator}`);
}

export function setsEqual(left: ReadonlySet<string>, right: ReadonlySet<string>): boolean {
  if (left.size !== right.size) return false;
  for (const key of left) {
    if (!right.has(key)) return false;
  }
  return true;
}

export function isOwnedMenuTarget(
  target: EventTarget | null,
  ownerId: string,
): target is HTMLElement {
  return (
    target instanceof HTMLElement
    && Boolean(target.closest(`[data-menu-owned-by="${ownerId}"]`))
  );
}

function isTextEditingControl(element: HTMLElement): boolean {
  if (element instanceof HTMLTextAreaElement) return true;
  if (!(element instanceof HTMLInputElement)) return element.isContentEditable;

  return /^(date|datetime-local|email|month|number|password|search|tel|text|time|url|week)$/.test(element.type);
}

export function shouldKeepNativeControlKeyHandling(
  element: HTMLElement | null,
  key: string,
): boolean {
  if (!element) return false;
  if (element instanceof HTMLSelectElement) {
    return true;
  }
  if (isTextEditingControl(element)) {
    return key !== "ArrowDown" && key !== "ArrowUp";
  }
  return false;
}

export function clickFocusedToggleControl(element: HTMLElement | null): boolean {
  if (
    element instanceof HTMLInputElement
    && (element.type === "checkbox" || element.type === "radio")
  ) {
    element.click();
    return true;
  }

  return false;
}

export function sanitizeTestIdPart(value: string): string {
  return value.replace(/[^a-zA-Z0-9_-]+/g, "-").replace(/^-+|-+$/g, "");
}

export function groupColorOptions(
  options: FilterHeaderColorOption[],
): Record<WorksheetColorTarget, FilterHeaderColorOption[]> {
  return {
    bgColor: options.filter((option) => option.target === "bgColor"),
    textColor: options.filter((option) => option.target === "textColor"),
  };
}

export function getColorTargetLabel(
  t: UiTranslator,
  target: WorksheetColorTarget,
): string {
  return target === "bgColor" ? t("filterMenu.cellColor") : t("filterMenu.textColor");
}
