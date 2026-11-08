import { iterateBounds, normalizeBounds, type RectBounds } from "./bounds";
import type { CellCoord, SelectionRange, SelectionState } from "./types";

export function normalizeRange(range: SelectionRange): RectBounds {
  return normalizeBounds(range);
}

export function isCellInRange(range: SelectionRange, row: number, col: number): boolean {
  const { topLeft, bottomRight } = normalizeRange(range);
  return row >= topLeft.row && row <= bottomRight.row && col >= topLeft.col && col <= bottomRight.col;
}

export function isCellSelected(selection: SelectionState, row: number, col: number): boolean {
  return selection.ranges.some((range) => isCellInRange(range, row, col));
}

export function* iterateRange(range: SelectionRange): Generator<CellCoord> {
  yield* iterateBounds(normalizeRange(range));
}

export function* iterateSelection(selection: SelectionState): Generator<CellCoord> {
  for (const range of selection.ranges) {
    yield* iterateRange(range);
  }
}

/**
 * Returns a non-overlapping rectangle decomposition for the union of the input
 * ranges. Adjacent horizontal intervals and identical intervals on consecutive
 * row spans are merged so consumers can expose compact multi-range selections.
 */
export function coalesceSelectionRanges(
  ranges: readonly SelectionRange[],
  work?: { charge(units: number): void },
): SelectionRange[] {
  if (ranges.length === 0) return [];

  type ColumnInterval = { startCol: number; endCol: number; whole?: SelectionRange["whole"] };
  const commonWhole = (a: SelectionRange["whole"], b: SelectionRange["whole"]): SelectionRange["whole"] => {
    if (a === b || b === "sheet") return a;
    return a === "sheet" ? b : undefined;
  };
  type RangeEvent = { add: number[]; remove: number[] };

  work?.charge(ranges.length);
  const normalized = ranges.map(normalizeRange);
  let wholeTop = Infinity, wholeBottom = -Infinity, wholeLeft = Infinity, wholeRight = -Infinity;
  const events = new Map<number, RangeEvent>();
  const eventForRow = (row: number): RangeEvent => {
    const existing = events.get(row);
    if (existing) return existing;
    const created = { add: [], remove: [] };
    events.set(row, created);
    return created;
  };

  normalized.forEach((bounds, index) => {
    const whole = ranges[index].whole;
    if (whole === "columns" || whole === "sheet") {
      wholeTop = Math.min(wholeTop, bounds.topLeft.row); wholeBottom = Math.max(wholeBottom, bounds.bottomRight.row);
    }
    if (whole === "rows" || whole === "sheet") {
      wholeLeft = Math.min(wholeLeft, bounds.topLeft.col); wholeRight = Math.max(wholeRight, bounds.bottomRight.col);
    }
    eventForRow(bounds.topLeft.row).add.push(index);
    eventForRow(bounds.bottomRight.row + 1).remove.push(index);
  });

  const active = new Map<number, ColumnInterval>();
  const output: SelectionRange[] = [];
  let openRanges = new Map<string, number>();
  let previousEventRow: number | null = null;

  const emitRowSpan = (startRow: number, endRow: number): void => {
    if (startRow > endRow || active.size === 0) {
      openRanges = new Map();
      return;
    }

    work?.charge(active.size);
    const intervals = [...active.values()].sort((left, right) => {
      work?.charge(1);
      return left.startCol - right.startCol || left.endCol - right.endCol;
    });
    const merged: ColumnInterval[] = [];
    for (const interval of intervals) {
      const previous = merged[merged.length - 1];
      if (previous && interval.startCol <= previous.endCol + 1) {
        previous.endCol = Math.max(previous.endCol, interval.endCol);
        previous.whole = commonWhole(previous.whole, interval.whole);
      } else {
        merged.push({ ...interval });
      }
    }

    const nextOpenRanges = new Map<string, number>();
    for (const interval of merged) {
      work?.charge(1);
      const key = `${interval.startCol}:${interval.endCol}`;
      const openIndex = openRanges.get(key);
      if (openIndex !== undefined && output[openIndex]?.end.row === startRow - 1) {
        output[openIndex]!.end.row = endRow;
        const whole = commonWhole(output[openIndex]!.whole, interval.whole);
        if (whole) output[openIndex]!.whole = whole; else delete output[openIndex]!.whole;
        nextOpenRanges.set(key, openIndex);
        continue;
      }

      const outputIndex = output.length;
      output.push({
        ...(interval.whole ? {whole: interval.whole} : {}),
        start: { row: startRow, col: interval.startCol },
        end: { row: endRow, col: interval.endCol },
      });
      nextOpenRanges.set(key, outputIndex);
    }
    openRanges = nextOpenRanges;
  };

  work?.charge(events.size);
  for (const row of [...events.keys()].sort((left, right) => {
    work?.charge(1);
    return left - right;
  })) {
    if (previousEventRow !== null) {
      emitRowSpan(previousEventRow, row - 1);
    }

    const event = events.get(row)!;
    work?.charge(event.remove.length + event.add.length);
    for (const index of event.remove) active.delete(index);
    for (const index of event.add) {
      const bounds = normalized[index]!;
      active.set(index, {
        whole: ranges[index].whole,
        startCol: bounds.topLeft.col,
        endCol: bounds.bottomRight.col,
      });
    }
    previousEventRow = row;
  }

  // A union decomposition may split a header band into finite pieces. Keep
  // intent only when the piece still covers the input's full flagged extent.
  for (const range of output) {
    if ((range.whole === "columns" || range.whole === "sheet") && (range.start.row !== wholeTop || range.end.row !== wholeBottom)
      || (range.whole === "rows" || range.whole === "sheet") && (range.start.col !== wholeLeft || range.end.col !== wholeRight)) delete range.whole;
  }
  return output;
}

export function getSelectionBounds(selection: {readonly ranges: readonly SelectionRange[]}): RectBounds {
  let minRow = Infinity;
  let minCol = Infinity;
  let maxRow = -Infinity;
  let maxCol = -Infinity;
  for (const range of selection.ranges) {
    const { topLeft, bottomRight } = normalizeRange(range);
    minRow = Math.min(minRow, topLeft.row);
    minCol = Math.min(minCol, topLeft.col);
    maxRow = Math.max(maxRow, bottomRight.row);
    maxCol = Math.max(maxCol, bottomRight.col);
  }
  return {
    topLeft: { row: minRow, col: minCol },
    bottomRight: { row: maxRow, col: maxCol },
  };
}

export function createSelection(coord: CellCoord): SelectionState {
  return {
    activeCell: coord,
    ranges: [{ start: coord, end: coord }],
  };
}
