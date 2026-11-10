import type { DeepReadonly } from "@msheet/core/readonly";
import { normalizeBounds, doBoundsIntersect, type RectBounds } from "@msheet/core/bounds";
import { coordToLabel, labelToCoord, letterToCol, MAX_ROWS, MAX_COLS, spansWholeAxis } from "@msheet/core/cell-address";
import {formatWorkbookWholeReference} from "./workbook-reference-pick";
import type {
  CellCoord,
  CellRange,
  ConditionalFormatRule,
  SelectionRange,
} from "@msheet/core/types";

export interface ConditionalFormatGridConfig {
  rows: number;
  cols: number;
}

export function formatCellRange(range: Pick<CellRange, "start" | "end">): string {
  const columns = spansWholeAxis(range, "row"), rows = spansWholeAxis(range, "col");
  if (columns || rows) {
    // Rule fields use the same whole labels as formula picks, without a sheet prefix.
    return formatWorkbookWholeReference({sheets: []}, {...range, ownerSheetId: "", sheetId: "",
      whole: columns && rows ? "sheet" : columns ? "columns" : "rows"})!;
  }
  const start = coordToLabel(range.start);
  const end = coordToLabel(range.end);
  return start === end ? start : `${start}:${end}`;
}

export function formatConditionalFormatRanges(
  ranges: readonly Pick<CellRange, "start" | "end">[],
  separator: string,
): string {
  return ranges.map(formatCellRange).join(`${separator} `);
}

function normalizeCellRef(ref: string): string {
  return ref.trim().replace(/\$/g, "");
}

function isCoordInGrid(coord: CellCoord, config: ConditionalFormatGridConfig): boolean {
  return (
    Number.isInteger(coord.row)
    && Number.isInteger(coord.col)
    && coord.row >= 0
    && coord.col >= 0
    && coord.row < config.rows
    && coord.col < config.cols
  );
}

export function parseCellRangeText(
  text: string,
  config: ConditionalFormatGridConfig,
): SelectionRange | null {
  const part = text.trim();
  if (part.length === 0 || part.includes("!")) return null;

  const refs = part.split(":");
  if (refs.length > 2) return null;

  const start = labelToCoord(normalizeCellRef(refs[0] ?? ""));
  const end = labelToCoord(normalizeCellRef(refs[1] ?? refs[0] ?? ""));
  if (!start || !end) return null;
  if (!isCoordInGrid(start, config) || !isCoordInGrid(end, config)) return null;

  return { start, end };
}

/** Rule coverage is authored in worksheet space, independently of the visible grid. */
export function parseRuleRangeText(text: string, separator: string): SelectionRange[] | null {
  const parts = text.trim().replace(/^=/, "").split(separator).map((part) => part.trim().replace(/\$/g, ""));
  if (parts.length === 0 || parts.some((part) => part.length === 0)) return null;

  const ranges: SelectionRange[] = [];
  for (const part of parts) {
    const refs = part.split(":");
    let range: SelectionRange | null = null;
    if (refs.length === 2 && refs.every(ref => /^[A-Z]+$/i.test(ref))) {
      range = {start: {row: 0, col: letterToCol(refs[0].toUpperCase())},
        end: {row: MAX_ROWS - 1, col: letterToCol(refs[1].toUpperCase())}};
    } else if (refs.length === 2 && refs.every(ref => /^\d+$/.test(ref))) {
      range = {start: {row: Number(refs[0]) - 1, col: 0}, end: {row: Number(refs[1]) - 1, col: MAX_COLS - 1}};
    } else {
      range = parseCellRangeText(part, {rows: MAX_ROWS, cols: MAX_COLS});
    }
    if (!range) return null;
    if (!isCoordInGrid(range.start, {rows: MAX_ROWS, cols: MAX_COLS}) || !isCoordInGrid(range.end, {rows: MAX_ROWS, cols: MAX_COLS})) return null;
    const bounds = normalizeBounds(range);
    ranges.push({start: bounds.topLeft, end: bounds.bottomRight});
  }
  return ranges;
}

export function normalizeConditionalFormatRanges(
  ranges: SelectionRange[],
  config: ConditionalFormatGridConfig,
): SelectionRange[] {
  const normalizedRanges: SelectionRange[] = [];

  for (const range of ranges) {
    if (!isCoordInGrid(range.start, config) || !isCoordInGrid(range.end, config)) {
      return [];
    }

    const bounds = normalizeBounds(range);
    normalizedRanges.push({
      start: { ...bounds.topLeft },
      end: { ...bounds.bottomRight },
    });
  }

  return normalizedRanges;
}

export function conditionalFormatRulesIntersectRanges(
  rules: readonly DeepReadonly<ConditionalFormatRule>[],
  ranges: readonly SelectionRange[],
): boolean {
  if (rules.length === 0 || ranges.length === 0) return false;

  const bounds = ranges.map((range) => normalizeBounds(range));
  return rules.some((rule) => (
    rule.ranges.some((range) => {
      const ruleBounds = normalizeBounds(range);
      return bounds.some((selectionBounds) => doBoundsIntersect(ruleBounds, selectionBounds));
    })
  ));
}

export function cellsForCellRange(range: Pick<CellRange, "start" | "end">): CellCoord[] {
  const cells: CellCoord[] = [];
  const startRow = Math.min(range.start.row, range.end.row);
  const endRow = Math.max(range.start.row, range.end.row);
  const startCol = Math.min(range.start.col, range.end.col);
  const endCol = Math.max(range.start.col, range.end.col);

  for (let row = startRow; row <= endRow; row += 1) {
    for (let col = startCol; col <= endCol; col += 1) {
      cells.push({ row, col });
    }
  }

  return cells;
}

export function intersectRectBounds(left: RectBounds, right: RectBounds): RectBounds | null {
  const top = Math.max(left.topLeft.row, right.topLeft.row);
  const bottom = Math.min(left.bottomRight.row, right.bottomRight.row);
  const leftCol = Math.max(left.topLeft.col, right.topLeft.col);
  const rightCol = Math.min(left.bottomRight.col, right.bottomRight.col);

  if (top > bottom || leftCol > rightCol) return null;
  return {
    topLeft: { row: top, col: leftCol },
    bottomRight: { row: bottom, col: rightCol },
  };
}

export function offsetRange(range: SelectionRange, rowOffset: number, colOffset: number): SelectionRange {
  return {
    start: {
      row: range.start.row + rowOffset,
      col: range.start.col + colOffset,
    },
    end: {
      row: range.end.row + rowOffset,
      col: range.end.col + colOffset,
    },
  };
}

export function boundsToSelectionRange(bounds: RectBounds, rowOffset = 0, colOffset = 0): SelectionRange {
  return {
    start: {
      row: bounds.topLeft.row + rowOffset,
      col: bounds.topLeft.col + colOffset,
    },
    end: {
      row: bounds.bottomRight.row + rowOffset,
      col: bounds.bottomRight.col + colOffset,
    },
  };
}
