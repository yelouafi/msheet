import type {
  CellCoord,
  SelectionRange,
} from "@msheet/core/types";
import type {
  PivotTableResultState,
} from "@msheet/workbook";
import type {
  PivotTabularLayoutCell,
} from "@msheet/pivot";

export type SpreadsheetPivotTableSelectionTarget =
  | "report"
  | "labels"
  | "values";

export function getPivotTableSelectionRanges(
  state: PivotTableResultState | undefined,
  target: SpreadsheetPivotTableSelectionTarget,
): SelectionRange[] {
  if (!state?.layout || !state.region) return [];
  if (target === "report") {
    return [{
      start: { ...state.region.range.start },
      end: { ...state.region.range.end },
    }];
  }

  const cells = state.layout.cells.filter((cell) => (
    target === "values"
      ? isPivotValueCell(cell)
      : isPivotLabelCell(cell)
  ));
  return coalescePivotSelectionCells(cells.map((cell) => ({
    row: state.region!.anchor.row + cell.offset.row,
    col: state.region!.anchor.col + cell.offset.col,
  })));
}

function isPivotLabelCell(cell: PivotTabularLayoutCell): boolean {
  return cell.role !== "blank" && !isPivotValueCell(cell);
}

function isPivotValueCell(cell: PivotTabularLayoutCell): boolean {
  return cell.role === "value"
    || cell.role === "rowSubtotal"
    || cell.role === "columnSubtotal"
    || cell.role === "subtotal"
    || cell.role === "rowGrandTotal"
    || cell.role === "columnGrandTotal"
    || cell.role === "grandTotal";
}

function coalescePivotSelectionCells(cells: readonly CellCoord[]): SelectionRange[] {
  const columnsByRow = new Map<number, Set<number>>();
  for (const cell of cells) {
    const columns = columnsByRow.get(cell.row) ?? new Set<number>();
    columns.add(cell.col);
    columnsByRow.set(cell.row, columns);
  }

  const ranges: SelectionRange[] = [];
  let active = new Map<string, SelectionRange>();
  let previousRow: number | null = null;

  for (const [row, columnSet] of [...columnsByRow].sort((a, b) => a[0] - b[0])) {
    if (previousRow !== null && row !== previousRow + 1) {
      ranges.push(...active.values());
      active = new Map();
    }
    const nextActive = new Map<string, SelectionRange>();
    for (const [startCol, endCol] of createColumnRuns([...columnSet].sort((a, b) => a - b))) {
      const key = `${startCol}:${endCol}`;
      const current = active.get(key);
      if (current) {
        current.end.row = row;
        nextActive.set(key, current);
      } else {
        nextActive.set(key, {
          start: { row, col: startCol },
          end: { row, col: endCol },
        });
      }
    }
    for (const [key, range] of active) {
      if (!nextActive.has(key)) ranges.push(range);
    }
    active = nextActive;
    previousRow = row;
  }
  ranges.push(...active.values());
  return ranges.sort((left, right) => (
    left.start.row - right.start.row
    || left.start.col - right.start.col
    || left.end.row - right.end.row
    || left.end.col - right.end.col
  ));
}

function createColumnRuns(columns: readonly number[]): Array<[number, number]> {
  const runs: Array<[number, number]> = [];
  let start = columns[0];
  let end = columns[0];
  if (start === undefined || end === undefined) return runs;
  for (let index = 1; index < columns.length; index += 1) {
    const col = columns[index]!;
    if (col === end + 1) {
      end = col;
      continue;
    }
    runs.push([start, end]);
    start = col;
    end = col;
  }
  runs.push([start, end]);
  return runs;
}
