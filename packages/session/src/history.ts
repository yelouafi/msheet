import type { DocumentSnapshot } from "@msheet/workbook";

const MAX_HISTORY_STACK = 50;

export interface HistoryEntry {
  before: DocumentSnapshot;
  after: DocumentSnapshot;
}

export interface HistoryState {
  undoStack: HistoryEntry[];
  redoStack: HistoryEntry[];
  /** Monotonic count of newly published undo entries. */
  historyPublicationVersion: number;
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
    historyPublicationVersion:
      currentHistory.historyPublicationVersion + 1,
  });
  return result;
}

/**
 * Async counterpart of `withHistoryResult`.
 *
 * The before snapshot is captured before work is scheduled and rebased onto
 * any history entries published while the command was in flight. Independent
 * worker-backed commands may compute concurrently, but their completed
 * snapshots still form a non-overlapping undo timeline.
 */
export async function withHistoryResultAsync<T>(
  getSnapshot: () => DocumentSnapshot,
  getHistory: () => HistoryState,
  setHistory: (state: Partial<HistoryState>) => void,
  action: () => Promise<T>,
  shouldRecord: (result: T) => boolean = (result) => Boolean(result),
): Promise<T> {
  const before = getSnapshot();
  const historyPublicationVersionAtStart =
    getHistory().historyPublicationVersion;
  const result = await action();
  if (!shouldRecord(result)) return result;

  const after = getSnapshot();
  const currentHistory = getHistory();
  const currentUndoStack = currentHistory.undoStack;
  const historyAdvancedWhileInFlight =
    currentHistory.historyPublicationVersion
      !== historyPublicationVersionAtStart;
  const rebasedBefore = historyAdvancedWhileInFlight
    ? currentUndoStack[currentUndoStack.length - 1]?.after ?? before
    : before;
  const entry: HistoryEntry = { before: rebasedBefore, after };
  const undoStack = [...currentUndoStack, entry];
  if (undoStack.length > MAX_HISTORY_STACK) undoStack.shift();

  setHistory({
    undoStack,
    redoStack: [],
    historyPublicationVersion:
      currentHistory.historyPublicationVersion + 1,
  });
  return result;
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
