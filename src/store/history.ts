import type { Worksheet } from "../core/types";
import { MAX_UNDO_STACK } from "../config";

export interface HistoryEntry {
  before: Record<string, Worksheet>;
  after: Record<string, Worksheet>;
}

export interface HistoryState {
  undoStack: HistoryEntry[];
  redoStack: HistoryEntry[];
}

/** Deep clone the cells of all sheets (for snapshotting) */
export function cloneSheets(sheets: Record<string, Worksheet>): Record<string, Worksheet> {
  const result: Record<string, Worksheet> = {};
  for (const [id, sheet] of Object.entries(sheets)) {
    result[id] = {
      ...sheet,
      cells: { ...sheet.cells },
      columnWidths: { ...sheet.columnWidths },
      rowHeights: { ...sheet.rowHeights },
    };
    // Deep clone each cell
    for (const [key, cell] of Object.entries(result[id].cells)) {
      result[id].cells[key] = {
        ...cell,
        format: cell.format ? { ...cell.format } : undefined,
      };
    }
  }
  return result;
}

/**
 * Wrap a mutating action to support undo/redo.
 * Takes a snapshot before, runs the action, takes a snapshot after.
 */
export function withHistory(
  getSheets: () => Record<string, Worksheet>,
  getHistory: () => HistoryState,
  setHistory: (state: Partial<HistoryState>) => void,
  _setSheets: (sheets: Record<string, Worksheet>) => void,
  action: () => void,
): void {
  const before = cloneSheets(getSheets());
  action();
  const after = cloneSheets(getSheets());

  const entry: HistoryEntry = { before, after };
  const undoStack = [...getHistory().undoStack, entry];
  if (undoStack.length > MAX_UNDO_STACK) undoStack.shift();

  setHistory({ undoStack, redoStack: [] });
}

export function undo(
  getSheets: () => Record<string, Worksheet>,
  getHistory: () => HistoryState,
  setHistory: (state: Partial<HistoryState>) => void,
  setSheets: (sheets: Record<string, Worksheet>) => void,
): void {
  const { undoStack, redoStack } = getHistory();
  if (undoStack.length === 0) return;

  const entry = undoStack[undoStack.length - 1];
  const newUndo = undoStack.slice(0, -1);
  const newRedo = [...redoStack, { before: cloneSheets(getSheets()), after: entry.before }];

  setSheets(cloneSheets(entry.before));
  setHistory({ undoStack: newUndo, redoStack: newRedo });
}

export function redo(
  getSheets: () => Record<string, Worksheet>,
  getHistory: () => HistoryState,
  setHistory: (state: Partial<HistoryState>) => void,
  setSheets: (sheets: Record<string, Worksheet>) => void,
): void {
  const { undoStack, redoStack } = getHistory();
  if (redoStack.length === 0) return;

  const entry = redoStack[redoStack.length - 1];
  const newRedo = redoStack.slice(0, -1);
  const newUndo = [...undoStack, { before: cloneSheets(getSheets()), after: entry.after }];

  setSheets(cloneSheets(entry.after));
  setHistory({ undoStack: newUndo, redoStack: newRedo });
}
