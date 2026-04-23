import type { CellData, WorksheetFilterCriterion } from "./engine/core/types";
import { isError } from "./engine/core/errors";
import { isNumericValue, numericToApproxNumber } from "./engine/numeric";

export function criterionForCell(cell: CellData | undefined): WorksheetFilterCriterion {
  if (!cell || (cell.input.trim() === "" && (cell.value === null || cell.value === ""))) {
    return { type: "blank" };
  }

  if (cell.value === null || cell.value === "") {
    return { type: "blank" };
  }

  if (typeof cell.value === "string" || typeof cell.value === "boolean") {
    return { type: "equals", value: cell.value };
  }

  if (isNumericValue(cell.value)) {
    return { type: "equals", value: numericToApproxNumber(cell.value) };
  }

  if (isError(cell.value)) {
    return { type: "equals", value: cell.value.toString() };
  }

  return { type: "blank" };
}

export function getWorksheetFilterCriterionKey(criterion: WorksheetFilterCriterion): string {
  switch (criterion.type) {
    case "blank":
    case "nonBlank":
      return criterion.type;
    case "equals":
    case "notEquals":
    case "contains":
    case "notContains":
      return `${criterion.type}:${typeof criterion.value === "string" ? criterion.value.toLowerCase() : String(criterion.value)}`;
    case "greaterThan":
    case "greaterThanOrEqual":
    case "lessThan":
    case "lessThanOrEqual":
      return `${criterion.type}:${criterion.value}`;
  }
}

export function worksheetFilterCriteriaEqual(
  left: WorksheetFilterCriterion | undefined,
  right: WorksheetFilterCriterion | undefined,
): boolean {
  if (!left || !right) return left === right;
  return getWorksheetFilterCriterionKey(left) === getWorksheetFilterCriterionKey(right);
}
