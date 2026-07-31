import type { DocumentSnapshot } from "@msheet/workbook";

const MAX_HISTORY_STACK = 50;

export interface HistoryEntry {
  before: DocumentSnapshot;
  after: DocumentSnapshot;
}

export interface HistoryState {
  undoStack: HistoryEntry[];
  redoStack: HistoryEntry[];
  /** Monotonic count of history-head movements. */
  historyHeadVersion: number;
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
  withHistoryResult(
    getSnapshot,
    getHistory,
    setHistory,
    () => {
      action();
      return true;
    },
  );
}

/**
 * Wraps a document command in history only when the command reports a change.
 */
export function withHistoryResult<T>(
  getSnapshot: () => DocumentSnapshot,
  getHistory: () => HistoryState,
  setHistory: (state: Partial<HistoryState>) => void,
  action: () => T,
  shouldRecord: (result: T) => boolean = (result) => Boolean(result),
): T {
  const before = getSnapshot();
  const result = action();
  if (!shouldRecord(result)) return result;

  const after = getSnapshot();

  const currentHistory = getHistory();
  const entry: HistoryEntry = { before, after };
  const undoStack = [...currentHistory.undoStack, entry];
  if (undoStack.length > MAX_HISTORY_STACK) undoStack.shift();

  setHistory({
    undoStack,
    redoStack: [],
    historyHeadVersion: currentHistory.historyHeadVersion + 1,
  });
  return result;
}

/**
 * Async counterpart of `withHistoryResult`.
 *
 * The before snapshot is captured before work is scheduled and rebased onto
 * the current history head when a publication, undo, or redo moves it while
 * the command is in flight. Independent worker-backed commands may compute
 * concurrently, but their completed snapshots still form a non-overlapping
 * undo timeline.
 */
export async function withHistoryResultAsync<T>(
  getSnapshot: () => DocumentSnapshot,
  getHistory: () => HistoryState,
  setHistory: (state: Partial<HistoryState>) => void,
  action: () => Promise<T>,
  shouldRecord: (result: T) => boolean = (result) => Boolean(result),
): Promise<T> {
  const before = getSnapshot();
  const historyHeadVersionAtStart = getHistory().historyHeadVersion;
  const result = await action();
  if (!shouldRecord(result)) return result;

  const after = getSnapshot();
  const currentHistory = getHistory();
  const currentUndoStack = currentHistory.undoStack;
  const historyHeadMovedWhileInFlight =
    currentHistory.historyHeadVersion !== historyHeadVersionAtStart;
  const rebasedBefore = historyHeadMovedWhileInFlight
    ? currentUndoStack[currentUndoStack.length - 1]?.after
      ?? currentHistory.redoStack[currentHistory.redoStack.length - 1]?.before
      ?? before
    : before;
  const entry: HistoryEntry = { before: rebasedBefore, after };
  const undoStack = [...currentUndoStack, entry];
  if (undoStack.length > MAX_HISTORY_STACK) undoStack.shift();

  setHistory({
    undoStack,
    redoStack: [],
    historyHeadVersion: currentHistory.historyHeadVersion + 1,
  });
  return result;
}

export function undo(
  getHistory: () => HistoryState,
  setHistory: (state: Partial<HistoryState>) => void,
  setDocument: (document: DocumentSnapshot) => void,
): void {
  const { undoStack, redoStack, historyHeadVersion } = getHistory();
  if (undoStack.length === 0) return;

  const entry = undoStack[undoStack.length - 1];
  const newUndo = undoStack.slice(0, -1);
  const newRedo = [...redoStack, entry];

  setDocument(entry.before);
  setHistory({
    undoStack: newUndo,
    redoStack: newRedo,
    historyHeadVersion: historyHeadVersion + 1,
  });
}

export function redo(
  getHistory: () => HistoryState,
  setHistory: (state: Partial<HistoryState>) => void,
  setDocument: (document: DocumentSnapshot) => void,
): void {
  const { undoStack, redoStack, historyHeadVersion } = getHistory();
  if (redoStack.length === 0) return;

  const entry = redoStack[redoStack.length - 1];
  const newRedo = redoStack.slice(0, -1);
  const newUndo = [...undoStack, entry];

  setDocument(entry.after);
  setHistory({
    undoStack: newUndo,
    redoStack: newRedo,
    historyHeadVersion: historyHeadVersion + 1,
  });
}
