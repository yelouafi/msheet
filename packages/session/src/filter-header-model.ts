import { normalizeBounds } from "@msheet/core/bounds";
import { cellKey, colToLetter } from "@msheet/core/cell-address";
import { isNumericValue } from "@msheet/core/numeric";
import type {
  CellData,
  SpreadsheetTable,
  Worksheet,
  WorksheetFilterCriterion,
  WorksheetFilterRegion,
  WorksheetFilterTarget,
} from "@msheet/core/types";
import {
  criterionForCell,
  getWorksheetFilterRegionsForSheet,
  getCellColorValue,
  getWorksheetFilterCriterionKey,
  worksheetFilterTargetsEqual,
} from "@msheet/core/worksheet-filters";
import { normalizeSpreadsheetTableStyleOptions } from "@msheet/core/tables";
import type { WorkbookReadView } from "@msheet/workbook";
import type {
  FilterCellDisplayResolver,
  FilterColumnValueType,
  FilterHeaderColorOption,
  FilterHeaderMenuBaseModel,
  FilterHeaderModel,
  FilterHeaderOption,
} from "./filter-menu";

type WorksheetReadView = WorkbookReadView<Worksheet>;

function getFilterRegionsForReadView(
  sheet: WorksheetReadView | undefined,
  tables: WorkbookReadView<Record<string, SpreadsheetTable>> | undefined,
): WorksheetFilterRegion[] {
  return getWorksheetFilterRegionsForSheet(sheet, tables);
}

function sortFilterHeaderOptions(options: FilterHeaderOption[]): FilterHeaderOption[] {
  const collator = new Intl.Collator(undefined, {
    numeric: true,
    sensitivity: "base",
  });

  return [...options].sort((left, right) => {
    const leftBlank = left.criterion.type === "blank";
    const rightBlank = right.criterion.type === "blank";
    if (leftBlank !== rightBlank) {
      return leftBlank ? 1 : -1;
    }

    return collator.compare(left.label, right.label);
  });
}

function sortFilterHeaderColorOptions(options: FilterHeaderColorOption[]): FilterHeaderColorOption[] {
  return [...options].sort((left, right) => {
    if (left.target !== right.target) {
      return left.target === "bgColor" ? -1 : 1;
    }
    return left.color.localeCompare(right.color);
  });
}

function inferFilterTypeFromCriterion(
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

function isNumericCellValue(cell: WorkbookReadView<CellData> | undefined): boolean {
  const value = cell?.value ?? null;
  return typeof value === "number" || isNumericValue(value);
}

function isDateCell(cell: WorkbookReadView<CellData> | undefined): boolean {
  return (
    cell?.source?.kind === "temporal"
    && cell.source.temporalKind !== "time"
    && isNumericCellValue(cell)
  );
}

function shouldShowFilterHeaderRegion(
  region: WorksheetFilterRegion,
  tables: Record<string, SpreadsheetTable> | undefined,
): boolean {
  if (region.target.kind !== "table") return true;

  const table = tables?.[region.target.tableId];
  if (!table) return false;

  const style = normalizeSpreadsheetTableStyleOptions(undefined, table.style);
  return style.showHeaderRow && style.showFilterButtons;
}

function inferFilterColumnValueTypeFromCells(
  sheet: WorksheetReadView,
  bounds: ReturnType<typeof normalizeBounds>,
  col: number,
): FilterColumnValueType | null {
  let dateCount = 0;
  let numberCount = 0;
  let booleanCount = 0;
  let textCount = 0;

  for (let row = bounds.topLeft.row + 1; row <= bounds.bottomRight.row; row += 1) {
    const cell = sheet.cells[cellKey(row, col)];
    const value = cell?.value ?? null;
    if (value === null || value === "") continue;

    if (isDateCell(cell)) {
      dateCount += 1;
    } else if (typeof value === "boolean") {
      booleanCount += 1;
    } else if (isNumericCellValue(cell)) {
      numberCount += 1;
    } else {
      textCount += 1;
    }
  }

  if (dateCount > 0 && numberCount === 0 && booleanCount === 0 && textCount === 0) {
    return "date";
  }
  if (numberCount > 0 && dateCount === 0 && booleanCount === 0 && textCount === 0) {
    return "number";
  }
  if (booleanCount > 0 && dateCount === 0 && numberCount === 0 && textCount === 0) {
    return "boolean";
  }
  return null;
}

function inferFilterColumnValueType(
  sheet: WorksheetReadView,
  bounds: ReturnType<typeof normalizeBounds>,
  col: number,
  options: FilterHeaderOption[],
  activeCriterion: WorksheetFilterCriterion | undefined,
): FilterColumnValueType {
  const cellType = inferFilterColumnValueTypeFromCells(sheet, bounds, col);
  if (cellType) return cellType;

  const criterionType = inferFilterTypeFromCriterion(activeCriterion);
  if (criterionType) return criterionType;

  let numberCount = 0;
  let booleanCount = 0;
  let textCount = 0;

  for (const option of options) {
    if (option.criterion.type !== "equals") continue;
    if (typeof option.criterion.value === "number") {
      numberCount += option.count;
    } else if (typeof option.criterion.value === "boolean") {
      booleanCount += option.count;
    } else {
      textCount += option.count;
    }
  }

  if (numberCount > 0 && textCount === 0 && booleanCount === 0) {
    return "number";
  }
  if (booleanCount > 0 && textCount === 0 && numberCount === 0) {
    return "boolean";
  }
  return "text";
}

export function buildFilterHeaderModel(
  sheet: WorksheetReadView | undefined,
  resolveDisplayText: FilterCellDisplayResolver,
  tables: Record<string, SpreadsheetTable> | undefined = undefined,
): FilterHeaderModel | null {
  const region = getFilterRegionsForReadView(sheet, tables)[0];
  return region
    ? buildFilterHeaderModelForRegion(
        sheet,
        region,
        resolveDisplayText,
        tables,
      )
    : null;
}

export function buildFilterHeaderModels(
  sheet: WorksheetReadView | undefined,
  resolveDisplayText: FilterCellDisplayResolver,
  tables: Record<string, SpreadsheetTable> | undefined = undefined,
): FilterHeaderModel[] {
  return getFilterRegionsForReadView(sheet, tables)
    .map((region) => buildFilterHeaderModelForRegion(
      sheet,
      region,
      resolveDisplayText,
      tables,
    ))
    .filter((model): model is FilterHeaderModel => model !== null);
}

export function buildFilterHeaderModelForRegion(
  sheet: WorksheetReadView | undefined,
  region: WorksheetFilterRegion,
  resolveDisplayText: FilterCellDisplayResolver,
  tables: Record<string, SpreadsheetTable> | undefined = undefined,
): FilterHeaderModel | null {
  if (!sheet || region.target.sheetId !== sheet.id) return null;
  if (!shouldShowFilterHeaderRegion(region, tables)) return null;

  const bounds = normalizeBounds(region.filter.range);
  const columns = [];

  for (let col = bounds.topLeft.col; col <= bounds.bottomRight.col; col += 1) {
    const headerCell = sheet.cells[cellKey(bounds.topLeft.row, col)];
    const sort = region.filter.sort?.col === col ? region.filter.sort : undefined;
    columns.push({
      col,
      headerLabel: resolveDisplayText(headerCell) || colToLetter(col),
      filtered: !!region.filter.criteria[col],
      sorted: !!sort,
      ...(sort ? { sort } : {}),
    });
  }

  return {
    target: region.target,
    bounds,
    columns,
  };
}

export function buildFilterHeaderMenuModel(
  sheet: WorksheetReadView | undefined,
  col: number,
  resolveDisplayText: FilterCellDisplayResolver,
  blanksLabel = "Blanks",
  tables: Record<string, SpreadsheetTable> | undefined = undefined,
): FilterHeaderMenuBaseModel | null {
  const region = getFilterRegionsForReadView(sheet, tables)[0];
  return region
    ? buildFilterHeaderMenuModelForRegion(
        sheet,
        tables,
        region.target,
        col,
        resolveDisplayText,
        blanksLabel,
      )
    : null;
}

export function buildFilterHeaderMenuModelForRegion(
  sheet: WorksheetReadView | undefined,
  tables: Record<string, SpreadsheetTable> | undefined,
  target: WorksheetFilterTarget,
  col: number,
  resolveDisplayText: FilterCellDisplayResolver,
  blanksLabel = "Blanks",
): FilterHeaderMenuBaseModel | null {
  const region = getFilterRegionsForReadView(sheet, tables)
    .find((candidate) => worksheetFilterTargetsEqual(candidate.target, target));
  if (!sheet || !region) return null;

  const bounds = normalizeBounds(region.filter.range);
  if (col < bounds.topLeft.col || col > bounds.bottomRight.col) return null;

  const optionsByKey = new Map<string, FilterHeaderOption>();
  for (let row = bounds.topLeft.row + 1; row <= bounds.bottomRight.row; row += 1) {
    const cell = sheet.cells[cellKey(row, col)];
    const criterion = criterionForCell(cell);
    const key = getWorksheetFilterCriterionKey(criterion);
    const existing = optionsByKey.get(key);
    if (existing) {
      existing.count += 1;
      continue;
    }

    optionsByKey.set(key, {
      key,
      label: criterion.type === "blank"
        ? blanksLabel
        : resolveDisplayText(cell) || ("value" in criterion ? String(criterion.value) : blanksLabel),
      count: 1,
      criterion,
    });
  }
  const options = sortFilterHeaderOptions([...optionsByKey.values()]);

  const activeCriterion = region.filter.criteria[col];
  const colorOptionsByKey = new Map<string, FilterHeaderColorOption>();
  for (let row = bounds.topLeft.row + 1; row <= bounds.bottomRight.row; row += 1) {
    const cell = sheet.cells[cellKey(row, col)];
    (["bgColor", "textColor"] as const).forEach((target) => {
      const color = getCellColorValue(cell, target);
      if (!color) return;
      const key = `${target}:${color}`;
      if (!colorOptionsByKey.has(key)) {
        colorOptionsByKey.set(key, {
          key,
          target,
          color,
        });
      }
    });
  }

  if (activeCriterion?.type === "color") {
    const color = activeCriterion.color?.toLowerCase();
    if (color) {
      const key = `${activeCriterion.target}:${color}`;
      if (!colorOptionsByKey.has(key)) {
        colorOptionsByKey.set(key, {
          key,
          target: activeCriterion.target,
          color,
        });
      }
    }
  }

  const colorOptions = sortFilterHeaderColorOptions([...colorOptionsByKey.values()]);
  const activeSort = region.filter.sort?.col === col ? region.filter.sort : undefined;

  return {
    target: region.target,
    col,
    options,
    sortColorOptions: colorOptions,
    filterColorOptions: colorOptions,
    columnValueType: inferFilterColumnValueType(sheet, bounds, col, options, activeCriterion),
    activeCriterion,
    activeSort,
  };
}
