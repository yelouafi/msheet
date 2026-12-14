import type { WorksheetFilterCriterion, WorksheetFilterSort } from "@msheet/core/types";
import { normalizeDocumentColor } from "@msheet/core/document-colors";
import { ownData } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import { readDocumentRecord } from "../model/document-record";
import type { AuthoredRangeFilter } from "../model/workbook";
import { prepareFilterDefinition } from "./filter-definition";

function entries(input: unknown, budget: CalculationBudget): [string, unknown][] {
  if (!input || typeof input !== "object" || Array.isArray(input)
    || ![null, Object.prototype].includes(Object.getPrototypeOf(input))) throw new TypeError("Invalid document filter map.");
  const fields = Object.getOwnPropertyDescriptors(input), keys = Reflect.ownKeys(fields);
  budget.charge("maxMaterializedCells", keys.length);
  return keys.map(key => {
    if (typeof key !== "string" || !("value" in fields[key])) throw new TypeError("Invalid document filter entry.");
    return [key, fields[key].value];
  });
}

function array(input: unknown, budget: CalculationBudget): unknown[] {
  if (!Array.isArray(input)) throw new TypeError("Invalid document filter list.");
  budget.charge("maxMaterializedCells", input.length);
  const result: unknown[] = [];
  for (let index = 0; index < input.length; index++) {
    const field = Object.getOwnPropertyDescriptor(input, String(index));
    if (!field || !("value" in field)) throw new TypeError("Invalid document filter list entry.");
    result.push(field.value);
  }
  return result;
}

function criterion(input: unknown, budget: CalculationBudget, leafOnly = false): WorksheetFilterCriterion {
  const record = readDocumentRecord(input, ["type", "value", "target", "color", "operator", "criteria", "values", "includeBlank", "dateGroups"]);
  const type = record.type;
  const allowed = type === "compound" ? ["type", "operator", "criteria"] : type === "oneOf" ? ["type", "values", "includeBlank", "dateGroups"]
    : type === "color" ? ["type", "target", "color"] : type === "blank" || type === "nonBlank" ? ["type"] : ["type", "value"];
  readDocumentRecord(record, allowed);
  if (type === "compound") {
    if (leafOnly) throw new TypeError("Compound filters require leaf criteria.");
    const children = array(record.criteria, budget);
    if (children.length !== 2) throw new TypeError("Compound filters require two criteria.");
    return {...record, criteria: children.map(child => criterion(child, budget, true))} as WorksheetFilterCriterion;
  }
  if (type === "oneOf") {
    if (leafOnly) throw new TypeError("Compound filters require leaf criteria.");
    return {...record, values: array(record.values, budget),
      ...(record.dateGroups === undefined ? {} : {dateGroups: array(record.dateGroups, budget)})} as WorksheetFilterCriterion;
  }
  // Scalar validation is shared with command preparation, after descriptor-safe capture.
  if (type === "color" && record.color !== undefined && typeof record.color !== "string") throw new TypeError("Invalid filter color.");
  return record as unknown as WorksheetFilterCriterion;
}

/** Decode persisted range filters without normalizing away invalid boundaries or
 * dropping unknown variant fields. Visibility snapshots are validated against the authored body. */
export function decodeDocumentFilters(input: unknown, grid: {readonly rows: number; readonly cols: number}, budget: CalculationBudget) {
  if (![grid.rows, grid.cols].every(value => Number.isSafeInteger(value) && value > 0)) throw new TypeError("Invalid filter grid.");
  const filters: Record<string, AuthoredRangeFilter> = Object.create(null);
  for (const [id, value] of entries(input, budget)) {
    if (!id.length) throw new TypeError("Invalid filter identity.");
    const filter = readDocumentRecord(value, ["range", "criteria", "sort", "hasHeaders", "hasTotals", "hiddenRows"]);
    if (typeof filter.hasHeaders !== "boolean" || typeof filter.hasTotals !== "boolean") throw new TypeError("Invalid filter header or totals flags.");
    const range = readDocumentRecord(filter.range, ["start", "end"]);
    const start = readDocumentRecord(range.start, ["row", "col"]), end = readDocumentRecord(range.end, ["row", "col"]);
    if (![start.row, start.col, end.row, end.col].every(value => typeof value === "number" && Number.isSafeInteger(value))) throw new TypeError("Invalid filter coordinates.");
    const bounds = {start: {row: start.row as number, col: start.col as number}, end: {row: end.row as number, col: end.col as number}};
    if (bounds.start.row > bounds.end.row || bounds.start.col > bounds.end.col) throw new TypeError("Document filter range must be ordered.");
    const criteria: Record<number, WorksheetFilterCriterion> = Object.create(null);
    for (const [key, item] of entries(filter.criteria, budget)) {
      const col = Number(key);
      if (!Number.isSafeInteger(col) || String(col) !== key) throw new TypeError("Invalid filter column.");
      criteria[col] = criterion(item, budget);
    }
    const prepared = prepareFilterDefinition(bounds, grid, criteria, budget);
    let sort: WorksheetFilterSort | undefined;
    if (filter.sort !== undefined) {
      const item = readDocumentRecord(filter.sort, ["kind", "col", "order", "target", "color"]);
      if (typeof item.col !== "number" || !Number.isSafeInteger(item.col) || item.col < bounds.start.col || item.col > bounds.end.col) throw new TypeError("Invalid filter sort column.");
      if (item.kind === "value") {
        readDocumentRecord(item, ["kind", "col", "order"]);
        if (item.order !== "asc" && item.order !== "desc") throw new TypeError("Invalid filter sort order.");
        sort = {kind: "value", col: item.col, order: item.order};
      } else if (item.kind === "color") {
        readDocumentRecord(item, ["kind", "col", "target", "color"]);
        if (item.target !== "bgColor" && item.target !== "textColor" || item.color !== undefined && typeof item.color !== "string") throw new TypeError("Invalid filter sort color.");
        const color = normalizeDocumentColor(item.color);
        if (item.color !== undefined && color === undefined) throw new TypeError("Invalid filter sort color.");
        sort = {kind: "color", col: item.col, target: item.target, ...(color === undefined ? {} : {color})};
      } else throw new TypeError("Invalid filter sort kind.");
    }
    const hiddenRows: Record<number, true> = {};
    if (filter.hiddenRows !== undefined) for (const [key, value] of entries(filter.hiddenRows, budget)) {
      const row = Number(key);
      if (!Number.isSafeInteger(row) || String(row) !== key || value !== true
        || row < bounds.start.row + Number(filter.hasHeaders) || row > bounds.end.row - Number(filter.hasTotals)
        || Object.keys(criteria).length === 0) throw new TypeError("Invalid filter visibility snapshot.");
      hiddenRows[row] = true;
    }
    filters[id] = {...prepared, hasHeaders: filter.hasHeaders, hasTotals: filter.hasTotals, ...(sort ? {sort} : {}),
      hiddenRows} as AuthoredRangeFilter;
  }
  return ownData(filters);
}
