import { cellKey } from "./core/cell-address";
import { isError } from "./core/errors";
import type { CellValue, Worksheet, WorksheetFilter, WorksheetFilterCriterion } from "./core/types";
import { isNumericValue, numericToApproxNumber } from "./numeric";
import { normalizeBounds } from "./merge-model";

export function cloneWorksheetFilter(filter: WorksheetFilter | undefined): WorksheetFilter | undefined {
  if (!filter) return undefined;
  return {
    range: {
      start: { ...filter.range.start },
      end: { ...filter.range.end },
      sheet: filter.range.sheet,
    },
    criteria: Object.fromEntries(
      Object.entries(filter.criteria).map(([col, criterion]) => [col, { ...criterion }]),
    ) as Record<number, WorksheetFilterCriterion>,
  };
}

export function evaluateWorksheetFilter(sheet: Worksheet, filter: WorksheetFilter): Record<number, boolean> {
  const bounds = normalizeBounds(filter.range);
  const criteria = Object.entries(filter.criteria)
    .map(([col, criterion]) => [Number(col), criterion] as const)
    .filter(([col]) => col >= bounds.topLeft.col && col <= bounds.bottomRight.col);
  const filteredRows: Record<number, boolean> = {};

  if (criteria.length === 0) return filteredRows;

  for (let row = bounds.topLeft.row + 1; row <= bounds.bottomRight.row; row += 1) {
    const visible = criteria.every(([col, criterion]) => {
      const value = sheet.cells[cellKey(row, col)]?.value ?? null;
      return matchesCriterion(value, criterion);
    });
    if (!visible) {
      filteredRows[row] = true;
    }
  }

  return filteredRows;
}

function matchesCriterion(value: CellValue, criterion: WorksheetFilterCriterion): boolean {
  switch (criterion.type) {
    case "blank":
      return isBlankValue(value);
    case "nonBlank":
      return !isBlankValue(value);
    case "equals":
      return equalsCriterionValue(value, criterion.value);
    case "notEquals":
      return !equalsCriterionValue(value, criterion.value);
    case "contains":
      return valueToText(value).includes(String(criterion.value).toLowerCase());
    case "notContains":
      return !valueToText(value).includes(String(criterion.value).toLowerCase());
    case "greaterThan":
      return compareNumberCriterion(value, criterion.value, (left, right) => left > right);
    case "greaterThanOrEqual":
      return compareNumberCriterion(value, criterion.value, (left, right) => left >= right);
    case "lessThan":
      return compareNumberCriterion(value, criterion.value, (left, right) => left < right);
    case "lessThanOrEqual":
      return compareNumberCriterion(value, criterion.value, (left, right) => left <= right);
  }
}

function isBlankValue(value: CellValue): boolean {
  return value === null || value === "";
}

function equalsCriterionValue(value: CellValue, criterionValue: string | number | boolean): boolean {
  if (typeof criterionValue === "number") {
    const numeric = valueToNumber(value);
    return numeric !== null && numeric === criterionValue;
  }

  if (typeof criterionValue === "boolean") {
    return value === criterionValue;
  }

  return valueToText(value) === criterionValue.toLowerCase();
}

function compareNumberCriterion(
  value: CellValue,
  criterionValue: number,
  compare: (left: number, right: number) => boolean,
): boolean {
  const numeric = valueToNumber(value);
  return numeric !== null && compare(numeric, criterionValue);
}

function valueToNumber(value: CellValue): number | null {
  if (typeof value === "number") return value;
  if (isNumericValue(value)) return numericToApproxNumber(value);
  return null;
}

function valueToText(value: CellValue): string {
  if (value === null) return "";
  if (typeof value === "string") return value.toLowerCase();
  if (typeof value === "number") return String(value).toLowerCase();
  if (typeof value === "boolean") return (value ? "TRUE" : "FALSE").toLowerCase();
  if (isNumericValue(value)) return String(numericToApproxNumber(value)).toLowerCase();
  if (isError(value)) return value.toString().toLowerCase();
  return "";
}
