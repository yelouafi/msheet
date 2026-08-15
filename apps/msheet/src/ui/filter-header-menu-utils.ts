import type {
  FilterHeaderColorOption,
  FilterMenuConditionDraft,
  FilterMenuConditionOperator,
  WorksheetColorTarget,
} from "./spreadsheet-ui-session";
import type { UiMessageKey } from "./ui-i18n";

type UiTranslator = (
  key: UiMessageKey,
  values?: Record<string, string | number>,
) => string;

export const EMPTY_CONDITION: FilterMenuConditionDraft = { operator: "chooseOne", value: "" };

export function getConditionOperatorLabel(
  t: UiTranslator,
  operator: FilterMenuConditionOperator,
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

export function shouldKeepNativeControlKeyHandling(
  element: HTMLElement | null,
  key: string,
): boolean {
  if (!element) return false;
  if (element instanceof HTMLSelectElement) {
    return key === "ArrowDown" || key === "ArrowUp" || key === "Home" || key === "End";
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
