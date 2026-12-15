import type { CellCoord, WorksheetFilterCriterion, WorksheetFilterDateGroup, WorksheetFilterLeafCriterion, WorksheetFilterValue } from "@msheet/core/types";
import { normalizeBounds } from "@msheet/core/bounds";
import { normalizeDocumentColor } from "@msheet/core/document-colors";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import { readDocumentRecord } from "../model/document-record";

/** Shared by command preparation and strict native document decode. */
function prepareDateGroups(input: unknown): WorksheetFilterDateGroup[] {
  if (!Array.isArray(input) || input.length === 0) throw new TypeError("Date groups must be a non-empty list.");
  const fields = ["year", "month", "day", "hour", "minute", "second"] as const;
  const ranges = [[1900, 9999], [1, 12], [1, 31], [0, 23], [0, 59], [0, 59]];
  return Array.from({length: input.length}, (_, index) => {
    if (!Object.hasOwn(input, index)) throw new TypeError("Date groups must not contain holes.");
    const item = input[index];
    const record = readDocumentRecord(item, ["grouping", ...fields]);
    const depth = fields.indexOf(record.grouping as typeof fields[number]);
    if (depth < 0) throw new TypeError("Invalid date group grouping.");
    for (const [index, field] of fields.entries()) {
      const value = record[field];
      if (index <= depth ? typeof value !== "number" || !Number.isInteger(value) || value < ranges[index][0] || value > ranges[index][1]
        : Object.hasOwn(record, field)) throw new TypeError("Invalid date group fields.");
    }
    return {...record} as unknown as WorksheetFilterDateGroup;
  });
}

const scalar = (value: unknown): value is WorksheetFilterValue => typeof value === "string" || typeof value === "boolean" || typeof value === "number" && Number.isFinite(value);
function leaf(input: Immutable<WorksheetFilterLeafCriterion>): WorksheetFilterLeafCriterion {
  if (!input || typeof input !== "object") throw new TypeError("Expected a filter criterion.");
  switch (input.type) {
    case "blank": case "nonBlank": return {type: input.type};
    case "equals": case "notEquals": case "contains": case "notContains": case "beginsWith": case "notBeginsWith": case "endsWith": case "notEndsWith":
      if (!scalar(input.value)) throw new TypeError("Filter values must be text, boolean or finite numbers.");
      return {type: input.type, value: input.value};
    case "greaterThan": case "greaterThanOrEqual": case "lessThan": case "lessThanOrEqual":
    case "dateEquals": case "dateNotEquals": case "dateBefore": case "dateOnOrBefore": case "dateAfter": case "dateOnOrAfter":
      if (typeof input.value !== "number" || !Number.isFinite(input.value)) throw new TypeError("Expected a finite filter threshold.");
      return {type: input.type, value: input.value};
    case "color": {
      if (input.target !== "bgColor" && input.target !== "textColor") throw new TypeError("Invalid filter color target.");
      const color = normalizeDocumentColor(input.color);
      if (input.color !== undefined && color === undefined) throw new TypeError("Invalid filter color.");
      return {type: "color", target: input.target, ...(color === undefined ? {} : {color})};
    }
    default: throw new TypeError("Unsupported filter criterion.");
  }
}

/** Validate owned plain input before it can reach the criterion evaluator. */
export function prepareFilterDefinition(range: {readonly start: CellCoord; readonly end: CellCoord} | undefined,
  grid: {readonly rows: number; readonly cols: number}, input: Readonly<Record<number, Immutable<WorksheetFilterCriterion>>>, budget: CalculationBudget) {
  const valid = (coord: CellCoord) => coord && Number.isSafeInteger(coord.row) && Number.isSafeInteger(coord.col)
    && coord.row >= 0 && coord.col >= 0 && coord.row < grid.rows && coord.col < grid.cols;
  if (!range || !valid(range.start) || !valid(range.end)) throw new TypeError("Filter range must be inside the worksheet.");
  if (!input || typeof input !== "object" || Array.isArray(input)) throw new TypeError("Expected filter criteria by worksheet column.");
  const bounds = normalizeBounds(range);
  const criteria: Record<number, WorksheetFilterCriterion> = Object.create(null);
  for (const [key, item] of Object.entries(input)) {
    budget.charge("maxMaterializedCells", 1);
    const col = Number(key);
    if (!Number.isSafeInteger(col) || String(col) !== key || col < bounds.topLeft.col || col > bounds.bottomRight.col) throw new TypeError("Filter column is outside its range.");
    if (!item || typeof item !== "object") throw new TypeError("Expected a filter criterion.");
    if (item.type === "compound") {
      if ((item.operator !== "and" && item.operator !== "or") || !Array.isArray(item.criteria) || item.criteria.length !== 2) throw new TypeError("Compound filters require two leaf criteria and an and/or operator.");
      criteria[col] = {type: "compound", operator: item.operator, criteria: [leaf(item.criteria[0]), leaf(item.criteria[1])]};
    } else if (item.type === "oneOf") {
      if (!Array.isArray(item.values) || item.includeBlank !== undefined && typeof item.includeBlank !== "boolean") throw new TypeError("Invalid filter value list.");
      budget.charge("maxMaterializedCells", item.values.length + (item.dateGroups?.length ?? 0));
      if (!item.values.every(scalar)) throw new TypeError("Filter values must be text, boolean or finite numbers.");
      criteria[col] = {type: "oneOf", values: [...item.values], ...(item.includeBlank === undefined ? {} : {includeBlank: item.includeBlank}),
        ...(item.dateGroups === undefined ? {} : {dateGroups: prepareDateGroups(item.dateGroups)})};
    } else criteria[col] = leaf(item);
  }
  return ownData({range: {start: bounds.topLeft, end: bounds.bottomRight}, criteria});
}
