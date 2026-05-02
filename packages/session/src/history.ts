import type { DocumentSnapshot } from "./workbook-boundary";

const MAX_HISTORY_STACK = 50;

export interface HistoryEntry {
  before: DocumentSnapshot;
  after: DocumentSnapshot;
}

export interface HistoryState {
  undoStack: HistoryEntry[];
  redoStack: HistoryEntry[];
}

/**
 * Wraps a mutating document command in the session undo/redo timeline.
 */
export function withHistory(
  getSnapshot: () => DocumentSnapshot,
  getHistory: () => HistoryState,
  setHistory: (state: Partial<HistoryState>) => void,
  action: () => void,
): void {
  const before = getSnapshot();
  action();
  const after = getSnapshot();

  const entry: HistoryEntry = { before, after };
  const undoStack = [...getHistory().undoStack, entry];
  if (undoStack.length > MAX_HISTORY_STACK) undoStack.shift();

  setHistory({ undoStack, redoStack: [] });
}

export function undo(
  getHistory: () => HistoryState,
  setHistory: (state: Partial<HistoryState>) => void,
  setDocument: (document: DocumentSnapshot) => void,
): void {
  const { undoStack, redoStack } = getHistory();
  if (undoStack.length === 0) return;

  const entry = undoStack[undoStack.length - 1];
  const newUndo = undoStack.slice(0, -1);
  const newRedo = [...redoStack, entry];

  setDocument(entry.before);
  setHistory({ undoStack: newUndo, redoStack: newRedo });
}

export function redo(
  getHistory: () => HistoryState,
  setHistory: (state: Partial<HistoryState>) => void,
  setDocument: (document: DocumentSnapshot) => void,
): void {
  const { undoStack, redoStack } = getHistory();
  if (redoStack.length === 0) return;

  const entry = redoStack[redoStack.length - 1];
  const newRedo = redoStack.slice(0, -1);
  const newUndo = [...undoStack, entry];

  setDocument(entry.after);
  setHistory({ undoStack: newUndo, redoStack: newRedo });
}
