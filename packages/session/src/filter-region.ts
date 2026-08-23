import { areBoundsEqual, normalizeBounds, type RectBounds } from "@msheet/core/bounds";
import { cellKey, parseKey } from "@msheet/core/cell-address";
import { getSelectionBounds } from "@msheet/core/selection";
import type {
  CellCoord,
  CellData,
  SelectionState,
  Worksheet,
  WorksheetFilterCriterion,
} from "@msheet/core/types";
import { criterionForCell } from "@msheet/core/worksheet-filters";
import type { WorkbookReadView } from "@msheet/workbook";

type WorksheetReadView = WorkbookReadView<Worksheet>;

export interface FilterGridConfig {
  rows: number;
  cols: number;
}

export interface SelectedCellFilterRequest {
  bounds: RectBounds;
  col: number;
  criterion: WorksheetFilterCriterion;
}

function cellHasContent(
  cell: WorkbookReadView<CellData> | undefined,
): cell is WorkbookReadView<CellData> {
  return !!cell && (cell.input.trim() !== "" || cell.value !== null);
}

function getUsedBounds(
  sheet: WorksheetReadView,
  config: FilterGridConfig,
): RectBounds | null {
  let minRow = Number.POSITIVE_INFINITY;
  let minCol = Number.POSITIVE_INFINITY;
  let maxRow = -1;
  let maxCol = -1;

  for (const [key, cell] of Object.entries(sheet.cells)) {
    if (!cellHasContent(cell)) continue;
    const coord = parseKey(key);
    if (
      coord.row < 0
      || coord.col < 0
      || coord.row >= config.rows
      || coord.col >= config.cols
    ) {
      continue;
    }

    minRow = Math.min(minRow, coord.row);
    minCol = Math.min(minCol, coord.col);
    maxRow = Math.max(maxRow, coord.row);
    maxCol = Math.max(maxCol, coord.col);
  }

  if (maxRow < 0 || maxCol < 0) return null;

  return {
    topLeft: { row: minRow, col: minCol },
    bottomRight: { row: maxRow, col: maxCol },
  };
}

function rowHasContent(
  sheet: WorksheetReadView,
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
  sheet: WorksheetReadView,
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

function boundsHaveContent(sheet: WorksheetReadView, bounds: RectBounds): boolean {
  for (let row = bounds.topLeft.row; row <= bounds.bottomRight.row; row += 1) {
    if (rowHasContent(sheet, row, bounds.topLeft.col, bounds.bottomRight.col)) {
      return true;
    }
  }
  return false;
}

function getCurrentRegionBounds(
  sheet: WorksheetReadView,
  activeCell: CellCoord,
  config: FilterGridConfig,
): RectBounds | null {
  if (
    activeCell.row < 0
    || activeCell.col < 0
    || activeCell.row >= config.rows
    || activeCell.col >= config.cols
  ) {
    return null;
  }

  const bounds: RectBounds = {
    topLeft: { ...activeCell },
    bottomRight: { ...activeCell },
  };

  let changed = true;
  while (changed) {
    changed = false;

    while (
      bounds.topLeft.row > 0
      && rowHasContent(sheet, bounds.topLeft.row - 1, bounds.topLeft.col, bounds.bottomRight.col)
    ) {
      bounds.topLeft.row -= 1;
      changed = true;
    }

    while (
      bounds.bottomRight.row + 1 < config.rows
      && rowHasContent(sheet, bounds.bottomRight.row + 1, bounds.topLeft.col, bounds.bottomRight.col)
    ) {
      bounds.bottomRight.row += 1;
      changed = true;
    }

    while (
      bounds.topLeft.col > 0
      && columnHasContent(sheet, bounds.topLeft.col - 1, bounds.topLeft.row, bounds.bottomRight.row)
    ) {
      bounds.topLeft.col -= 1;
      changed = true;
    }

    while (
      bounds.bottomRight.col + 1 < config.cols
      && columnHasContent(sheet, bounds.bottomRight.col + 1, bounds.topLeft.row, bounds.bottomRight.row)
    ) {
      bounds.bottomRight.col += 1;
      changed = true;
    }
  }

  return boundsHaveContent(sheet, bounds) ? bounds : null;
}

function isFilterableBounds(bounds: RectBounds, activeCell: CellCoord): boolean {
  return (
    activeCell.row > bounds.topLeft.row
    && activeCell.row <= bounds.bottomRight.row
    && activeCell.col >= bounds.topLeft.col
    && activeCell.col <= bounds.bottomRight.col
  );
}

function getSelectedRangeFilterBounds(selection: SelectionState): RectBounds | null {
  if (selection.ranges.length !== 1) return null;

  const bounds = normalizeBounds(getSelectionBounds(selection));
  return bounds.topLeft.row < bounds.bottomRight.row ? bounds : null;
}

export function getCreatableRangeFilterBounds(
  sheet: WorksheetReadView,
  selection: SelectionState,
  config: FilterGridConfig,
): RectBounds | null {
  const selectedBounds = getSelectedRangeFilterBounds(selection);
  if (selectedBounds) {
    return selectedBounds;
  }

  if (selection.ranges.length !== 1) return null;

  const currentRegionBounds = getCurrentRegionBounds(sheet, selection.activeCell, config);
  if (!currentRegionBounds) return null;

  return currentRegionBounds.topLeft.row < currentRegionBounds.bottomRight.row
    ? currentRegionBounds
    : null;
}

export function getSelectedCellFilterRequest(
  sheet: WorksheetReadView,
  selection: SelectionState,
  config: FilterGridConfig,
): SelectedCellFilterRequest | null {
  const activeCell = selection.activeCell;
  const criterion = criterionForCell(
    sheet.cells[cellKey(activeCell.row, activeCell.col)],
  );
  if (selection.ranges.length === 1) {
    const selectedBounds = getSelectionBounds(selection);
    if (isFilterableBounds(selectedBounds, activeCell)) {
      return {
        bounds: selectedBounds,
        col: activeCell.col,
        criterion,
      };
    }
  }

  const existingFilterBounds = sheet.filters ? normalizeBounds(sheet.filters.range) : null;
  if (existingFilterBounds && isFilterableBounds(existingFilterBounds, activeCell)) {
    return {
      bounds: existingFilterBounds,
      col: activeCell.col,
      criterion,
    };
  }

  const currentRegionBounds = getCurrentRegionBounds(sheet, activeCell, config);
  if (currentRegionBounds && isFilterableBounds(currentRegionBounds, activeCell)) {
    return {
      bounds: currentRegionBounds,
      col: activeCell.col,
      criterion,
    };
  }

  const usedBounds = getUsedBounds(sheet, config);
  if (!usedBounds || !isFilterableBounds(usedBounds, activeCell)) {
    return null;
  }

  return {
    bounds: usedBounds,
    col: activeCell.col,
    criterion,
  };
}

export function canCreateRangeFilterFromSelection(
  sheet: WorksheetReadView | undefined,
  selection: SelectionState,
  config: FilterGridConfig,
): boolean {
  if (!sheet) return false;
  const bounds = getCreatableRangeFilterBounds(sheet, selection, config);
  if (!bounds) return false;

  const existingBounds = sheet.filters ? normalizeBounds(sheet.filters.range) : null;
  if (!existingBounds) return true;
  if (!areBoundsEqual(existingBounds, bounds)) return true;
  return Object.keys(sheet.filters?.criteria ?? {}).length > 0;
}
