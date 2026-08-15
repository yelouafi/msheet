import { normalizeBounds, type RectBounds } from "@msheet/core/bounds";
import { getOwnerCellForBorderEdge, parseBorderEdgeKey } from "@msheet/core/borders";
import { cellKey, parseKey } from "@msheet/core/cell-address";
import { isError } from "@msheet/core/errors";
import { isNumericValue } from "@msheet/core/numeric";
import { coalesceSelectionRanges } from "@msheet/core/selection";
import type {
  CellCoord,
  CellData,
  CellFormat,
  MergeRegion,
  SelectionRange,
  Worksheet,
} from "@msheet/core/types";
import { isWorksheetOutlineIndexHidden } from "@msheet/core/worksheet-outline";

export interface WorkbookGridConfig {
  rows: number;
  cols: number;
}

export interface WorksheetCurrentRegionWithinCellLimitResult {
  bounds: RectBounds | null;
  exceededCellLimit: boolean;
}

export type SpreadsheetSpecialCellKind =
  | "blanks"
  | "constants"
  | "dataValidation"
  | "formulas"
  | "errors";

export type SpreadsheetSpecialCellValueType =
  | "numbers"
  | "text"
  | "logicals"
  | "errors";

export interface SpreadsheetSpecialCellOptions {
  valueTypes?: readonly SpreadsheetSpecialCellValueType[];
}

function isCoordInGrid(coord: CellCoord, config: WorkbookGridConfig): boolean {
  return (
    Number.isInteger(coord.row)
    && Number.isInteger(coord.col)
    && coord.row >= 0
    && coord.col >= 0
    && coord.row < config.rows
    && coord.col < config.cols
  );
}

function cellHasContent(cell: CellData | undefined): boolean {
  return !!cell && (cell.input.trim() !== "" || cell.value !== null);
}

function cellHasFormat(format: CellFormat | undefined): boolean {
  return !!format && Object.values(format).some((value) => value !== undefined);
}

function cellIsUsed(cell: CellData | undefined): boolean {
  return cellHasContent(cell) || cellHasFormat(cell?.format) || cell?.spill !== undefined;
}

function isWorksheetRowVisible(sheet: Worksheet, row: number): boolean {
  return !sheet.hiddenRows?.[row]
    && !sheet.filteredRows?.[row]
    && !isWorksheetOutlineIndexHidden(sheet.rowGroups, row);
}

function isWorksheetColumnVisible(sheet: Worksheet, col: number): boolean {
  return !sheet.hiddenColumns?.[col]
    && !isWorksheetOutlineIndexHidden(sheet.columnGroups, col);
}

function getCellValueType(cell: CellData | undefined): SpreadsheetSpecialCellValueType | null {
  const value = cell?.value;
  if (isError(value)) return "errors";
  if (typeof value === "boolean") return "logicals";
  if (typeof value === "string") return "text";
  if (isNumericValue(value)) return "numbers";

  switch (cell?.source?.kind) {
    case "number":
    case "temporal":
      return "numbers";
    case "text":
      return "text";
    case "boolean":
      return "logicals";
    default:
      return null;
  }
}

function cellMatchesValueTypes(
  cell: CellData | undefined,
  valueTypes: readonly SpreadsheetSpecialCellValueType[] | undefined,
): boolean {
  if (!valueTypes) return true;
  const valueType = getCellValueType(cell);
  return !!valueType && valueTypes.includes(valueType);
}

function cellMatchesKind(
  cell: CellData | undefined,
  kind: SpreadsheetSpecialCellKind,
  options?: SpreadsheetSpecialCellOptions,
): boolean {
  switch (kind) {
    case "blanks":
      return !cellHasContent(cell);
    case "constants":
      return (
        !!cell
        && cellHasContent(cell)
        && cell.source?.kind !== "formula"
        && cell.spill?.kind !== "child"
        && cellMatchesValueTypes(cell, options?.valueTypes)
      );
    case "formulas":
      return cell?.source?.kind === "formula" && cellMatchesValueTypes(cell, options?.valueTypes);
    case "errors":
      return isError(cell?.value);
    case "dataValidation":
      return false;
  }
}

function addCoordToUsedBounds(
  current: RectBounds | null,
  coord: CellCoord,
  config: WorkbookGridConfig,
): RectBounds | null {
  if (!isCoordInGrid(coord, config)) return current;
  if (!current) {
    return {
      topLeft: { ...coord },
      bottomRight: { ...coord },
    };
  }

  return {
    topLeft: {
      row: Math.min(current.topLeft.row, coord.row),
      col: Math.min(current.topLeft.col, coord.col),
    },
    bottomRight: {
      row: Math.max(current.bottomRight.row, coord.row),
      col: Math.max(current.bottomRight.col, coord.col),
    },
  };
}

function addMergeToUsedBounds(
  current: RectBounds | null,
  merge: MergeRegion,
  config: WorkbookGridConfig,
): RectBounds | null {
  let next = current;
  next = addCoordToUsedBounds(next, merge.start, config);
  next = addCoordToUsedBounds(next, merge.end, config);
  return next;
}

function addBoundsToUsedBounds(
  current: RectBounds | null,
  bounds: RectBounds,
  config: WorkbookGridConfig,
): RectBounds | null {
  const clamped = clampBoundsToGrid(normalizeBounds(bounds), config);
  if (!clamped) return current;

  let next = current;
  next = addCoordToUsedBounds(next, clamped.topLeft, config);
  next = addCoordToUsedBounds(next, clamped.bottomRight, config);
  return next;
}

function addBorderEdgeToUsedBounds(
  current: RectBounds | null,
  key: string,
  edge: Worksheet["borderEdges"][string],
  config: WorkbookGridConfig,
): RectBounds | null {
  const edgeRef = parseBorderEdgeKey(key);
  if (!edgeRef) return current;

  let next = current;
  if (edge.start) {
    const coord = getOwnerCellForBorderEdge(edgeRef, "start");
    if (coord) next = addCoordToUsedBounds(next, coord, config);
  }
  if (edge.end) {
    const coord = getOwnerCellForBorderEdge(edgeRef, "end");
    if (coord) next = addCoordToUsedBounds(next, coord, config);
  }
  return next;
}

function rowHasContent(
  sheet: Worksheet,
  row: number,
  startCol: number,
  endCol: number,
): boolean {
  for (let col = startCol; col <= endCol; col += 1) {
    if (cellHasContent(sheet.cells[cellKey(row, col)])) {
      return true;
    }
  }
  return false;
}

function columnHasContent(
  sheet: Worksheet,
  col: number,
  startRow: number,
  endRow: number,
): boolean {
  for (let row = startRow; row <= endRow; row += 1) {
    if (cellHasContent(sheet.cells[cellKey(row, col)])) {
      return true;
    }
  }
  return false;
}

function boundsHaveContent(sheet: Worksheet, bounds: RectBounds): boolean {
  for (let row = bounds.topLeft.row; row <= bounds.bottomRight.row; row += 1) {
    if (rowHasContent(sheet, row, bounds.topLeft.col, bounds.bottomRight.col)) {
      return true;
    }
  }
  return false;
}

function clampBoundsToGrid(bounds: RectBounds, config: WorkbookGridConfig): RectBounds | null {
  if (
    config.rows <= 0
    || config.cols <= 0
    || bounds.bottomRight.row < 0
    || bounds.bottomRight.col < 0
    || bounds.topLeft.row >= config.rows
    || bounds.topLeft.col >= config.cols
  ) {
    return null;
  }

  const topLeft = {
    row: Math.max(0, Math.min(bounds.topLeft.row, config.rows - 1)),
    col: Math.max(0, Math.min(bounds.topLeft.col, config.cols - 1)),
  };
  const bottomRight = {
    row: Math.max(0, Math.min(bounds.bottomRight.row, config.rows - 1)),
    col: Math.max(0, Math.min(bounds.bottomRight.col, config.cols - 1)),
  };

  if (topLeft.row > bottomRight.row || topLeft.col > bottomRight.col) {
    return null;
  }

  return { topLeft, bottomRight };
}

function pushSpecialCellRun(
  ranges: SelectionRange[],
  row: number,
  startCol: number,
  endCol: number,
): void {
  const previous = ranges[ranges.length - 1];
  if (
    previous
    && previous.start.col === startCol
    && previous.end.col === endCol
    && previous.end.row === row - 1
  ) {
    previous.end = { row, col: endCol };
    return;
  }

  ranges.push({
    start: { row, col: startCol },
    end: { row, col: endCol },
  });
}

export function getWorksheetUsedRange(
  sheet: Worksheet | undefined,
  config: WorkbookGridConfig,
): RectBounds | null {
  if (!sheet) return null;

  let bounds: RectBounds | null = null;
  for (const [key, cell] of Object.entries(sheet.cells)) {
    if (!cellIsUsed(cell)) continue;
    bounds = addCoordToUsedBounds(bounds, parseKey(key), config);
  }

  for (const merge of Object.values(sheet.merges ?? {})) {
    bounds = addMergeToUsedBounds(bounds, merge, config);
  }

  for (const [key, edge] of Object.entries(sheet.borderEdges ?? {})) {
    bounds = addBorderEdgeToUsedBounds(bounds, key, edge, config);
  }

  for (const rule of sheet.conditionalFormats ?? []) {
    for (const range of rule.ranges) {
      bounds = addBoundsToUsedBounds(bounds, normalizeBounds(range), config);
    }
  }

  for (const rule of sheet.dataValidationRules ?? []) {
    for (const range of rule.ranges) {
      bounds = addBoundsToUsedBounds(bounds, normalizeBounds(range), config);
    }
  }

  return bounds;
}

export function getWorksheetLastUsedCell(
  sheet: Worksheet | undefined,
  config: WorkbookGridConfig,
): CellCoord | null {
  const usedRange = getWorksheetUsedRange(sheet, config);
  return usedRange ? { ...usedRange.bottomRight } : null;
}

export function getWorksheetCurrentRegion(
  sheet: Worksheet | undefined,
  activeCell: CellCoord,
  config: WorkbookGridConfig,
): RectBounds | null {
  return getWorksheetCurrentRegionWithinCellLimit(
    sheet,
    activeCell,
    config,
    Number.POSITIVE_INFINITY,
  ).bounds;
}

export function getWorksheetCurrentRegionWithinCellLimit(
  sheet: Worksheet | undefined,
  activeCell: CellCoord,
  config: WorkbookGridConfig,
  maxCells: number,
): WorksheetCurrentRegionWithinCellLimitResult {
  if (!sheet || !isCoordInGrid(activeCell, config)) {
    return { bounds: null, exceededCellLimit: false };
  }

  const cellLimit = Number.isFinite(maxCells)
    ? Math.max(0, Math.floor(maxCells))
    : Number.POSITIVE_INFINITY;

  const bounds: RectBounds = {
    topLeft: { ...activeCell },
    bottomRight: { ...activeCell },
  };

  const exceedsCellLimit = (): boolean => (
    (bounds.bottomRight.row - bounds.topLeft.row + 1)
    * (bounds.bottomRight.col - bounds.topLeft.col + 1)
    > cellLimit
  );
  if (exceedsCellLimit()) {
    return { bounds, exceededCellLimit: true };
  }

  let changed = true;
  while (changed) {
    changed = false;

    while (
      bounds.topLeft.row > 0
      && rowHasContent(sheet, bounds.topLeft.row - 1, bounds.topLeft.col, bounds.bottomRight.col)
    ) {
      bounds.topLeft.row -= 1;
      changed = true;
      if (exceedsCellLimit()) {
        return { bounds, exceededCellLimit: true };
      }
    }

    while (
      bounds.bottomRight.row + 1 < config.rows
      && rowHasContent(sheet, bounds.bottomRight.row + 1, bounds.topLeft.col, bounds.bottomRight.col)
    ) {
      bounds.bottomRight.row += 1;
      changed = true;
      if (exceedsCellLimit()) {
        return { bounds, exceededCellLimit: true };
      }
    }

    while (
      bounds.topLeft.col > 0
      && columnHasContent(sheet, bounds.topLeft.col - 1, bounds.topLeft.row, bounds.bottomRight.row)
    ) {
      bounds.topLeft.col -= 1;
      changed = true;
      if (exceedsCellLimit()) {
        return { bounds, exceededCellLimit: true };
      }
    }

    while (
      bounds.bottomRight.col + 1 < config.cols
      && columnHasContent(sheet, bounds.bottomRight.col + 1, bounds.topLeft.row, bounds.bottomRight.row)
    ) {
      bounds.bottomRight.col += 1;
      changed = true;
      if (exceedsCellLimit()) {
        return { bounds, exceededCellLimit: true };
      }
    }
  }

  return {
    bounds: boundsHaveContent(sheet, bounds)
      ? bounds
      : {
          topLeft: { ...activeCell },
          bottomRight: { ...activeCell },
        },
    exceededCellLimit: false,
  };
}

export function findWorksheetCellsByKind(
  sheet: Worksheet | undefined,
  bounds: RectBounds,
  config: WorkbookGridConfig,
  kind: SpreadsheetSpecialCellKind,
  options?: SpreadsheetSpecialCellOptions,
): SelectionRange[] {
  const searchBounds = clampBoundsToGrid(bounds, config);
  if (!sheet || !searchBounds) return [];

  if (kind === "dataValidation") {
    const matches = (sheet.dataValidationRules ?? []).flatMap((rule) => (
      rule.ranges.flatMap((range) => {
        const ruleBounds = clampBoundsToGrid(normalizeBounds(range), config);
        if (!ruleBounds) return [];

        const top = Math.max(searchBounds.topLeft.row, ruleBounds.topLeft.row);
        const left = Math.max(searchBounds.topLeft.col, ruleBounds.topLeft.col);
        const bottom = Math.min(searchBounds.bottomRight.row, ruleBounds.bottomRight.row);
        const right = Math.min(searchBounds.bottomRight.col, ruleBounds.bottomRight.col);
        if (top > bottom || left > right) return [];

        return [{
          start: { row: top, col: left },
          end: { row: bottom, col: right },
        }];
      })
    ));
    return coalesceSelectionRanges(matches);
  }

  const ranges: SelectionRange[] = [];
  for (let row = searchBounds.topLeft.row; row <= searchBounds.bottomRight.row; row += 1) {
    let runStartCol: number | null = null;

    for (let col = searchBounds.topLeft.col; col <= searchBounds.bottomRight.col; col += 1) {
      const matches = cellMatchesKind(sheet.cells[cellKey(row, col)], kind, options);
      if (matches) {
        runStartCol ??= col;
        continue;
      }

      if (runStartCol !== null) {
        pushSpecialCellRun(ranges, row, runStartCol, col - 1);
        runStartCol = null;
      }
    }

    if (runStartCol !== null) {
      pushSpecialCellRun(ranges, row, runStartCol, searchBounds.bottomRight.col);
    }
  }

  return coalesceSelectionRanges(ranges);
}

export function findWorksheetVisibleCells(
  sheet: Worksheet | undefined,
  bounds: RectBounds,
  config: WorkbookGridConfig,
): SelectionRange[] {
  const searchBounds = clampBoundsToGrid(bounds, config);
  if (!sheet || !searchBounds) return [];

  const ranges: SelectionRange[] = [];
  for (let row = searchBounds.topLeft.row; row <= searchBounds.bottomRight.row; row += 1) {
    if (!isWorksheetRowVisible(sheet, row)) continue;

    let runStartCol: number | null = null;
    for (let col = searchBounds.topLeft.col; col <= searchBounds.bottomRight.col; col += 1) {
      if (isWorksheetColumnVisible(sheet, col)) {
        runStartCol ??= col;
        continue;
      }

      if (runStartCol !== null) {
        pushSpecialCellRun(ranges, row, runStartCol, col - 1);
        runStartCol = null;
      }
    }

    if (runStartCol !== null) {
      pushSpecialCellRun(ranges, row, runStartCol, searchBounds.bottomRight.col);
    }
  }

  return ranges;
}
