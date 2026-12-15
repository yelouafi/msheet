import { cellKey } from "./cell-address";
import { isError } from "./errors";
import type {
  CellData,
  CellValue,
  SpreadsheetTable,
  Worksheet,
  WorksheetColorTarget,
  WorksheetFilter,
  WorksheetFilterCriterion,
  WorksheetFilterLeafCriterion,
  WorksheetFilterRegion,
  WorksheetFilterTarget,
  WorksheetFilterSort,
  WorksheetFilterValue,
} from "./types";
import { isNumericValue, numericToApproxNumber } from "./numeric";
import { normalizeBounds } from "./bounds";
import type { DeepReadonly } from "./readonly";
import { getSerialDateParts } from "./temporal";

export function criterionForCell(
  cell: DeepReadonly<CellData> | undefined,
): WorksheetFilterCriterion {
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

export function cloneWorksheetFilter(
  filter: DeepReadonly<WorksheetFilter> | undefined,
): WorksheetFilter | undefined {
  if (!filter) return undefined;
  return {
    range: {
      start: { ...filter.range.start },
      end: { ...filter.range.end },
      sheet: filter.range.sheet,
    },
    criteria: Object.fromEntries(
      Object.entries(filter.criteria).map(([col, criterion]) => [col, cloneFilterCriterion(criterion)]),
    ) as Record<number, WorksheetFilterCriterion>,
    sort: cloneWorksheetFilterSort(filter.sort),
  };
}

export function createWorksheetRangeFilterTarget(sheetId: string): WorksheetFilterTarget {
  return { kind: "range", sheetId };
}

export function createWorksheetTableFilterTarget(
  table: DeepReadonly<Pick<SpreadsheetTable, "id" | "sheetId">>,
): WorksheetFilterTarget {
  return {
    kind: "table",
    sheetId: table.sheetId,
    tableId: table.id,
  };
}

export function getWorksheetFilterTargetKey(target: WorksheetFilterTarget): string {
  return target.kind === "range"
    ? `range:${target.sheetId}`
    : `table:${target.sheetId}:${target.tableId}`;
}

export function worksheetFilterTargetsEqual(
  left: WorksheetFilterTarget,
  right: WorksheetFilterTarget,
): boolean {
  return getWorksheetFilterTargetKey(left) === getWorksheetFilterTargetKey(right);
}

export function getWorksheetFilterTargetSheetId(target: WorksheetFilterTarget): string {
  return target.sheetId;
}

export function createWorksheetRangeFilterRegion(
  sheetId: string,
  filter: DeepReadonly<WorksheetFilter> | undefined,
): WorksheetFilterRegion | null {
  return filter
    ? {
        target: createWorksheetRangeFilterTarget(sheetId),
        filter: cloneWorksheetFilter(filter)!,
      }
    : null;
}

export function createWorksheetTableFilterRegion(
  table: DeepReadonly<SpreadsheetTable>,
): WorksheetFilterRegion {
  const bounds = normalizeBounds(table.range);
  const filterBounds = table.showTotals && bounds.bottomRight.row > bounds.topLeft.row
    ? {
        topLeft: bounds.topLeft,
        bottomRight: {
          row: bounds.bottomRight.row - 1,
          col: bounds.bottomRight.col,
        },
      }
    : bounds;
  return {
    target: createWorksheetTableFilterTarget(table),
    filter: {
      range: {
        start: { ...filterBounds.topLeft },
        end: { ...filterBounds.bottomRight },
        sheet: table.range.sheet,
      },
      criteria: Object.fromEntries(
        Object.entries(table.filter?.criteria ?? {}).map(([col, criterion]) => [
          col,
          cloneFilterCriterion(criterion),
        ]),
      ) as Record<number, WorksheetFilterCriterion>,
      sort: cloneWorksheetFilterSort(table.filter?.sort),
    },
  };
}

export function getWorksheetFilterRegionsForSheet(
  sheet: DeepReadonly<Worksheet> | undefined,
  tables: DeepReadonly<Record<string, SpreadsheetTable>> | undefined = undefined,
): WorksheetFilterRegion[] {
  const region = sheet ? createWorksheetRangeFilterRegion(sheet.id, sheet.filters) : null;
  if (!sheet) return [];

  return [
    ...(region ? [region] : []),
    ...Object.values(tables ?? {})
      .filter((table) => table.sheetId === sheet.id)
      .map(createWorksheetTableFilterRegion),
  ];
}

export function cloneWorksheetFilterSort(
  sort: DeepReadonly<WorksheetFilterSort> | undefined,
): WorksheetFilterSort | undefined {
  if (!sort) return undefined;
  return sort.kind === "value"
    ? { ...sort }
    : {
        ...sort,
        ...(sort.color ? { color: sort.color } : {}),
      };
}

export function cloneFilterCriterion(
  criterion: DeepReadonly<WorksheetFilterCriterion>,
): WorksheetFilterCriterion {
  switch (criterion.type) {
    case "oneOf":
      return {
        type: "oneOf",
        values: [...criterion.values],
        includeBlank: criterion.includeBlank,
        ...(criterion.dateGroups ? {dateGroups: criterion.dateGroups.map(group => ({...group}))} : {}),
      };
    case "compound":
      return {
        type: "compound",
        operator: criterion.operator,
        criteria: [
          cloneLeafFilterCriterion(criterion.criteria[0]),
          cloneLeafFilterCriterion(criterion.criteria[1]),
        ],
      };
    default:
      return { ...criterion };
  }
}

export function getWorksheetFilterValueKey(value: WorksheetFilterValue): string {
  return typeof value === "string"
    ? `string:${value.toLowerCase()}`
    : `${typeof value}:${String(value)}`;
}

export function normalizeWorksheetColor(color: string | null | undefined): string | null {
  const trimmed = color?.trim().toLowerCase();
  return trimmed ? trimmed : null;
}

export function getCellColorValue(
  cell: DeepReadonly<CellData> | undefined,
  target: WorksheetColorTarget,
): string | null {
  const color = target === "bgColor" ? cell?.format?.bgColor : cell?.format?.textColor;
  if (color !== undefined && typeof color !== "string") throw new TypeError("Color criteria require resolved concrete colors.");
  return normalizeWorksheetColor(color);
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
    case "beginsWith":
    case "notBeginsWith":
    case "endsWith":
    case "notEndsWith":
      return `${criterion.type}:${getWorksheetFilterValueKey(criterion.value)}`;
    case "greaterThan":
    case "greaterThanOrEqual":
    case "lessThan":
    case "lessThanOrEqual":
    case "dateEquals":
    case "dateNotEquals":
    case "dateBefore":
    case "dateOnOrBefore":
    case "dateAfter":
    case "dateOnOrAfter":
      return `${criterion.type}:${criterion.value}`;
    case "color":
      return `color:${criterion.target}:${criterion.color ? normalizeWorksheetColor(criterion.color) : "default"}`;
    case "compound":
      return `compound:${criterion.operator}:${criterion.criteria.map(getWorksheetFilterCriterionKey).join("::")}`;
    case "oneOf":
      return `oneOf:${criterion.values.map(getWorksheetFilterValueKey).join("|")}:blank=${criterion.includeBlank ? "1" : "0"}${criterion.dateGroups ? `:groups=${JSON.stringify(criterion.dateGroups.map(group => [group.grouping, group.year, group.month, group.day, group.hour, group.minute, group.second]))}` : ""}`;
  }
}

export function worksheetFilterCriteriaEqual(
  left: WorksheetFilterCriterion | undefined,
  right: WorksheetFilterCriterion | undefined,
): boolean {
  if (!left || !right) return left === right;
  return getWorksheetFilterCriterionKey(left) === getWorksheetFilterCriterionKey(right);
}

export function evaluateWorksheetFilter(sheet: Worksheet, filter: WorksheetFilter,
  classification?: (row: number, col: number) => Parameters<typeof matchesWorksheetFilterCriterion>[2]): Record<number, boolean> {
  const bounds = normalizeBounds(filter.range);
  const criteria = Object.entries(filter.criteria)
    .map(([col, criterion]) => [Number(col), criterion] as const)
    .filter(([col]) => col >= bounds.topLeft.col && col <= bounds.bottomRight.col);
  const filteredRows: Record<number, boolean> = {};

  if (criteria.length === 0) return filteredRows;

  for (let row = bounds.topLeft.row + 1; row <= bounds.bottomRight.row; row += 1) {
    const visible = criteria.every(([col, criterion]) => {
      const cell = sheet.cells[cellKey(row, col)];
      return matchesWorksheetFilterCriterion(cell, criterion, classification?.(row, col));
    });
    if (!visible) {
      filteredRows[row] = true;
    }
  }

  return filteredRows;
}

export function evaluateWorksheetFilterRegions(
  sheet: Worksheet,
  regions: readonly WorksheetFilterRegion[],
  classification?: (row: number, col: number) => Parameters<typeof matchesWorksheetFilterCriterion>[2],
): Record<number, boolean> {
  const filteredRows: Record<number, boolean> = {};

  for (const region of regions) {
    if (getWorksheetFilterTargetSheetId(region.target) !== sheet.id) continue;
    Object.assign(filteredRows, evaluateWorksheetFilter(sheet, region.filter, classification));
  }

  return filteredRows;
}

/** Evaluate an effective cell without granting mutable worksheet access. */
export function matchesWorksheetFilterCriterion(cell: CellData | undefined, criterion: WorksheetFilterCriterion,
  context?: {readonly temporalKind: "date" | "date-time" | "time" | undefined}): boolean {
  switch (criterion.type) {
    case "compound":
      return criterion.operator === "and"
        ? criterion.criteria.every((item) => matchesLeafCriterion(cell, item))
        : criterion.criteria.some((item) => matchesLeafCriterion(cell, item));
    case "oneOf":
      if (criterion.dateGroups && !context) throw new TypeError("Date group criteria require resolved temporal classification.");
      return (
        (criterion.includeBlank && isBlankValue(cell?.value ?? null))
        || (criterion.dateGroups && (context!.temporalKind === "date" || context!.temporalKind === "date-time")
          ? matchesDateGroups(cell, criterion.dateGroups, context!.temporalKind)
          : criterion.values.some((candidate) => equalsCriterionValue(cell?.value ?? null, candidate)))
      );
    default:
      return matchesLeafCriterion(cell, criterion);
  }
}

function matchesDateGroups(cell: CellData | undefined,
  groups: NonNullable<Extract<WorksheetFilterCriterion, {type: "oneOf"}>["dateGroups"]>,
  temporalKind: "date" | "date-time" | "time" | undefined): boolean {
  if (temporalKind !== "date" && temporalKind !== "date-time" || !isNumericValue(cell?.value)) return false;
  const serial = numericToApproxNumber(cell.value);
  if (!(serial >= 0 && serial < 2958466)) return false;
  const parts = getSerialDateParts(serial);
  if (parts.year < 1900 || parts.year > 9999) return false;
  const components = {year: parts.year, month: parts.month, day: parts.day,
    hour: parts.hours24, minute: parts.minutes, second: parts.seconds};
  const fields = ["year", "month", "day", "hour", "minute", "second"] as const;
  return groups.some(group => fields.slice(0, fields.indexOf(group.grouping) + 1)
    .every(field => components[field] === group[field]));
}

function matchesLeafCriterion(cell: CellData | undefined, criterion: WorksheetFilterLeafCriterion): boolean {
  const value = cell?.value ?? null;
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
    case "beginsWith":
      return valueToText(value).startsWith(String(criterion.value).toLowerCase());
    case "notBeginsWith":
      return !valueToText(value).startsWith(String(criterion.value).toLowerCase());
    case "endsWith":
      return valueToText(value).endsWith(String(criterion.value).toLowerCase());
    case "notEndsWith":
      return !valueToText(value).endsWith(String(criterion.value).toLowerCase());
    case "greaterThan":
      return compareNumberCriterion(value, criterion.value, (left, right) => left > right);
    case "greaterThanOrEqual":
      return compareNumberCriterion(value, criterion.value, (left, right) => left >= right);
    case "lessThan":
      return compareNumberCriterion(value, criterion.value, (left, right) => left < right);
    case "lessThanOrEqual":
      return compareNumberCriterion(value, criterion.value, (left, right) => left <= right);
    case "dateEquals":
      return dateEqualsCriterionValue(value, criterion.value);
    case "dateNotEquals":
      return !dateEqualsCriterionValue(value, criterion.value);
    case "dateBefore":
      return compareDateCriterion(value, criterion.value, (left, right) => left < right);
    case "dateOnOrBefore":
      return compareDateCriterion(value, criterion.value, (left, right) => left <= right);
    case "dateAfter":
      return compareDateCriterion(value, criterion.value, (left, right) => left > right);
    case "dateOnOrAfter":
      return compareDateCriterion(value, criterion.value, (left, right) => left >= right);
    case "color":
      return getCellColorValue(cell, criterion.target) === normalizeWorksheetColor(criterion.color);
  }
}

function isBlankValue(value: CellValue): boolean {
  return value === null || value === "";
}

function equalsCriterionValue(value: CellValue, criterionValue: WorksheetFilterValue): boolean {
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

function valueToDateDay(value: CellValue): number | null {
  const numeric = valueToNumber(value);
  if (numeric === null || !Number.isFinite(numeric)) return null;
  return Math.floor(numeric);
}

function criterionDateDay(criterionValue: number): number | null {
  if (!Number.isFinite(criterionValue)) return null;
  return Math.floor(criterionValue);
}

function dateEqualsCriterionValue(value: CellValue, criterionValue: number): boolean {
  const day = valueToDateDay(value);
  const criterionDay = criterionDateDay(criterionValue);
  return day !== null && criterionDay !== null && day === criterionDay;
}

function compareDateCriterion(
  value: CellValue,
  criterionValue: number,
  compare: (left: number, right: number) => boolean,
): boolean {
  const day = valueToDateDay(value);
  const criterionDay = criterionDateDay(criterionValue);
  return day !== null && criterionDay !== null && compare(day, criterionDay);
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

function cloneLeafFilterCriterion(
  criterion: DeepReadonly<WorksheetFilterLeafCriterion>,
): WorksheetFilterLeafCriterion {
  return { ...criterion };
}
