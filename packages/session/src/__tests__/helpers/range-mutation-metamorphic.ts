import { getCellBorderStyle } from "@msheet/core/borders";
import { SpreadsheetError } from "@msheet/core/errors";
import { isNumericValue } from "@msheet/core/numeric";
import type {
  CellCommentThread,
  CellCoord,
  CellData,
  CellNote,
  SelectionRange,
} from "@msheet/core/types";
import type { SpreadsheetEngine } from "@msheet/workbook";
import type { SpreadsheetSession } from "../../SpreadsheetSession";

export const RANGE_MUTATION_CASE_SEEDS = [
  0x1357_9bdf,
  0x2468_ace0,
  0x5eed_c11f,
  0xc0ff_ee11,
  0xdead_beef,
] as const;

export const RANGE_MUTATION_THREAD: CellCommentThread = {
  persons: [{
    id: "11111111-1111-4111-8111-111111111111",
    displayName: "Ada",
    userId: "ada@example.test",
  }, {
    id: "22222222-2222-4222-8222-222222222222",
    displayName: "Lin",
  }],
  comments: [{
    id: "aaaaaaaa-aaaa-4aaa-8aaa-aaaaaaaaaaaa",
    personId: "11111111-1111-4111-8111-111111111111",
    createdAt: "2026-08-21T10:00:00.000Z",
    text: "Ask Lin",
    mentions: [{
      id: "bbbbbbbb-bbbb-4bbb-8bbb-bbbbbbbbbbbb",
      personId: "22222222-2222-4222-8222-222222222222",
      startIndex: 4,
      length: 3,
    }],
  }, {
    id: "cccccccc-cccc-4ccc-8ccc-cccccccccccc",
    parentId: "aaaaaaaa-aaaa-4aaa-8aaa-aaaaaaaaaaaa",
    personId: "22222222-2222-4222-8222-222222222222",
    createdAt: "2026-08-21T10:05:00.000Z",
    text: "Reviewed",
    done: true,
  }],
};

export class ReplayableRangeMutationCase {
  private state: number;

  constructor(readonly seed: number) {
    this.state = seed >>> 0;
  }

  boolean(probability = 0.5): boolean {
    return this.next() < probability;
  }

  integer(min: number, max: number): number {
    return min + Math.floor(this.next() * (max - min + 1));
  }

  pick<T>(values: readonly T[]): T {
    return values[this.integer(0, values.length - 1)]!;
  }

  private next(): number {
    this.state = (Math.imul(this.state, 1_664_525) + 1_013_904_223) >>> 0;
    return this.state / 0x1_0000_0000;
  }
}

export function seedLabel(seed: number): string {
  return `seed=0x${seed.toString(16).padStart(8, "0")}`;
}

export function attachCellAnnotations(
  engine: SpreadsheetEngine,
  sheetId: string,
  coord: CellCoord,
  input: { note?: CellNote; commentThread?: CellCommentThread },
): void {
  const cell = engine.getCellData(sheetId, coord.row, coord.col);
  if (!cell) throw new Error("Expected an existing cell for annotations");
  const result = engine.writeCells([{
    kind: "input",
    sheetId,
    row: coord.row,
    col: coord.col,
    input: cell.input,
    format: cell.format,
    note: input.note ?? null,
    commentThread: input.commentThread ?? null,
  }]);
  if (!result.ok) throw new Error("Expected annotations to be written");
}

export interface RangeMutationCellProjection {
  borders: Record<"bottom" | "left" | "right" | "top", unknown>;
  commentThread: CellCommentThread | null;
  format: CellData["format"] | null;
  hyperlink: CellData["hyperlink"] | null;
  input: string;
  note: CellNote | null;
  source: CellData["source"] | null;
  spill: CellData["spill"] | null;
  validation: unknown;
  value: unknown;
}

export interface RangeMutationSheetProjection {
  cells: Array<Array<RangeMutationCellProjection | null>>;
  columnWidths: Record<number, number>;
  filteredRows: Record<number, boolean>;
  filters: unknown;
  hiddenColumns: Record<number, boolean>;
  hiddenRows: Record<number, boolean>;
  merges: unknown[];
}

export function captureRangeMutationSheet(
  engine: SpreadsheetEngine,
  sheetId: string,
  range: SelectionRange,
): RangeMutationSheetProjection {
  const startRow = Math.min(range.start.row, range.end.row);
  const endRow = Math.max(range.start.row, range.end.row);
  const startCol = Math.min(range.start.col, range.end.col);
  const endCol = Math.max(range.start.col, range.end.col);
  const sheet = engine.createDocumentSnapshot().sheets[sheetId];
  if (!sheet) throw new Error(`Unknown sheet ${sheetId}`);
  const cells: RangeMutationSheetProjection["cells"] = [];
  for (let row = startRow; row <= endRow; row += 1) {
    const projectedRow: Array<RangeMutationCellProjection | null> = [];
    for (let col = startCol; col <= endCol; col += 1) {
      const cell = engine.createCellSnapshot(sheetId, row, col);
      projectedRow.push(cell ? {
        borders: {
          bottom: cloneOrNull(getCellBorderStyle(sheet.borderEdges, row, col, "bottom")),
          left: cloneOrNull(getCellBorderStyle(sheet.borderEdges, row, col, "left")),
          right: cloneOrNull(getCellBorderStyle(sheet.borderEdges, row, col, "right")),
          top: cloneOrNull(getCellBorderStyle(sheet.borderEdges, row, col, "top")),
        },
        commentThread: cloneOrNull(cell.commentThread),
        format: cloneOrNull(cell.format),
        hyperlink: cloneOrNull(cell.hyperlink),
        input: cell.input,
        note: cloneOrNull(cell.note),
        source: cloneOrNull(cell.source),
        spill: cloneOrNull(cell.spill),
        validation: projectValidation(engine, sheetId, { row, col }),
        value: projectValue(engine, cell.value),
      } : null);
    }
    cells.push(projectedRow);
  }

  return {
    cells,
    columnWidths: { ...sheet.columnWidths },
    filteredRows: { ...(sheet.filteredRows ?? {}) },
    filters: cloneOrNull(sheet.filters),
    hiddenColumns: { ...(sheet.hiddenColumns ?? {}) },
    hiddenRows: { ...(sheet.hiddenRows ?? {}) },
    merges: Object.values(sheet.merges).map((merge) => structuredClone(merge)),
  };
}

export function captureHistoryShape(session: SpreadsheetSession): {
  redo: string[];
  undo: string[];
} {
  const state = session.getState();
  return {
    redo: state.redoStack.map((entry) => entry.kind),
    undo: state.undoStack.map((entry) => entry.kind),
  };
}

function cloneOrNull<T>(value: T | undefined | null): T | null {
  return value === undefined || value === null ? null : structuredClone(value);
}

function projectValue(engine: SpreadsheetEngine, value: CellData["value"]): unknown {
  if (value instanceof SpreadsheetError) {
    return { error: value.type, message: value.message };
  }
  return isNumericValue(value)
    ? engine.getNumericBackend().toApproxNumber(value)
    : value;
}

function projectValidation(
  engine: SpreadsheetEngine,
  sheetId: string,
  coord: CellCoord,
): unknown {
  const rule = engine.getDataValidationRule(sheetId, coord);
  if (!rule) return null;
  const { id: _id, ...semantic } = rule;
  return structuredClone(semantic);
}
