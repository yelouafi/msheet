import { isNumericValue, type NumericBackend } from "@msheet/core/numeric";
import type { CellValue } from "@msheet/core/types";
import { getPivotGroupedMemberDisplayValue } from "../grouped-member-display";
import type {
  PivotFieldId,
  PivotFilter,
  PivotItemFilterMode,
  PivotLabelFilterOperator,
  PivotRecord,
  PivotSourceField,
} from "../types";

export interface CompiledPivotItemFilter {
  kind: "items";
  fieldId: PivotFieldId;
  mode: PivotItemFilterMode;
  itemKeys: ReadonlySet<string>;
}

export interface CompiledPivotLabelFilter {
  kind: "label";
  fieldId: PivotFieldId;
  operator: PivotLabelFilterOperator;
  value: string;
}

export type CompiledPivotFilter =
  | CompiledPivotItemFilter
  | CompiledPivotLabelFilter;

export function compilePivotRecordFilters(
  filters: readonly PivotFilter[],
  numericBackend: NumericBackend,
  locale?: string,
): readonly CompiledPivotFilter[] {
  return filters.flatMap((filter): readonly CompiledPivotFilter[] => {
    if (filter.kind === "label") {
      return [{
        kind: "label",
        fieldId: filter.fieldId,
        operator: filter.operator,
        value: normalizePivotLabelText(filter.value, locale),
      }];
    }
    if (filter.kind === "value" || filter.kind === "rank") return [];
    return [{
      kind: "items",
      fieldId: filter.fieldId,
      mode: filter.mode,
      itemKeys: new Set(filter.items.map((item) => (
        createPivotItemKey(item, numericBackend)
      ))),
    }];
  });
}

export function recordMatchesPivotFilters(
  record: PivotRecord,
  filters: readonly CompiledPivotFilter[],
  numericBackend: NumericBackend,
  fieldById: ReadonlyMap<PivotFieldId, PivotSourceField>,
  locale?: string,
): boolean {
  return filters.every((filter) => {
    const value = record[filter.fieldId] ?? null;
    if (filter.kind === "label") {
      return matchesPivotLabelFilter(
        createPivotLabelText(
          getPivotGroupedMemberDisplayValue(
            fieldById.get(filter.fieldId),
            value,
          ),
          numericBackend,
        ),
        filter.operator,
        filter.value,
        locale,
      );
    }
    const matches = filter.itemKeys.has(
      createPivotItemKey(value, numericBackend),
    );
    return filter.mode === "include" ? matches : !matches;
  });
}

export function matchesPivotLabelFilter(
  label: string,
  operator: PivotLabelFilterOperator,
  value: string,
  locale?: string,
): boolean {
  const normalizedLabel = normalizePivotLabelText(label, locale);
  switch (operator) {
    case "equals":
      return normalizedLabel === value;
    case "notEquals":
      return normalizedLabel !== value;
    case "beginsWith":
      return normalizedLabel.startsWith(value);
    case "endsWith":
      return normalizedLabel.endsWith(value);
    case "contains":
      return normalizedLabel.includes(value);
    case "doesNotContain":
      return !normalizedLabel.includes(value);
  }
}

export function createPivotLabelText(
  value: CellValue,
  numericBackend: NumericBackend,
): string {
  if (value === null) return "";
  if (isNumericValue(value)) {
    return String(numericBackend.toApproxNumber(value));
  }
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  if (typeof value === "string") return value;
  return value.toString();
}

export function createPivotItemKey(
  value: CellValue,
  numericBackend: NumericBackend,
): string {
  if (value === null) return "blank";
  if (isNumericValue(value)) {
    return `number:${numericBackend.toCanonicalString(value)}`;
  }
  if (typeof value === "string") return `string:${value.length}:${value}`;
  if (typeof value === "boolean") return `boolean:${value ? "true" : "false"}`;
  return `error:${value.type}`;
}

function normalizePivotLabelText(value: string, locale?: string): string {
  return locale ? value.toLocaleLowerCase(locale) : value.toLocaleLowerCase();
}
