import type { WorkbookHistoryCheckpoint } from "@msheet/workbook";

const MAX_HISTORY_STACK = 50;

export interface SnapshotHistoryEntry {
  kind: "snapshot";
  before: WorkbookHistoryCheckpoint;
  after: WorkbookHistoryCheckpoint;
}

export type HistoryEntry = SnapshotHistoryEntry;

export interface HistoryState {
  undoStack: HistoryEntry[];
  redoStack: HistoryEntry[];
  /** Monotonic count of history-head movements. */
  historyHeadVersion: number;
}

export function recordHistoryEntry(
  getHistory: () => HistoryState,
  setHistory: (state: Partial<HistoryState>) => void,
  entry: HistoryEntry,
): void {
  const currentHistory = getHistory();
  const undoStack = [...currentHistory.undoStack, entry];
  if (undoStack.length > MAX_HISTORY_STACK) undoStack.shift();
  setHistory({
    undoStack,
    redoStack: [],
    historyHeadVersion: currentHistory.historyHeadVersion + 1,
  });
}

/**
 * Wraps a mutating document command in the session undo/redo timeline using
 * opaque, engine-owned checkpoints.
 */
export function withHistory(
  getSnapshot: () => WorkbookHistoryCheckpoint,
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
  getSnapshot: () => WorkbookHistoryCheckpoint,
  getHistory: () => HistoryState,
  setHistory: (state: Partial<HistoryState>) => void,
  action: () => T,
  shouldRecord: (result: T) => boolean = (result) => Boolean(result),
): T {
  const before = getSnapshot();
  const result = action();
  if (!shouldRecord(result)) return result;

  const after = getSnapshot();

  recordHistoryEntry(getHistory, setHistory, { kind: "snapshot", before, after });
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
  getSnapshot: () => WorkbookHistoryCheckpoint,
  getHistory: () => HistoryState,
  setHistory: (state: Partial<HistoryState>) => void,
  action: () => Promise<T>,
  shouldRecord: (result: T) => boolean = (result) => Boolean(result),
  getMovedHeadSnapshot?: () => WorkbookHistoryCheckpoint | undefined,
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
  const latestUndoEntry = currentUndoStack[currentUndoStack.length - 1];
  const latestRedoEntry = currentHistory.redoStack[currentHistory.redoStack.length - 1];
  const movedHeadSnapshot = getMovedHeadSnapshot?.()
    ?? latestUndoEntry?.after
    ?? latestRedoEntry?.before;
  const rebasedBefore = historyHeadMovedWhileInFlight
    ? movedHeadSnapshot ?? before
    : before;
  const entry: SnapshotHistoryEntry = { kind: "snapshot", before: rebasedBefore, after };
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
  applyEntry: (entry: HistoryEntry, direction: "undo" | "redo") => void,
): void {
  const { undoStack, redoStack, historyHeadVersion } = getHistory();
  if (undoStack.length === 0) return;

  const entry = undoStack[undoStack.length - 1];
  const newUndo = undoStack.slice(0, -1);
  const newRedo = [...redoStack, entry];

  applyEntry(entry, "undo");
  setHistory({
    undoStack: newUndo,
    redoStack: newRedo,
    historyHeadVersion: historyHeadVersion + 1,
  });
}

export function redo(
  getHistory: () => HistoryState,
  setHistory: (state: Partial<HistoryState>) => void,
  applyEntry: (entry: HistoryEntry, direction: "undo" | "redo") => void,
): void {
  const { undoStack, redoStack, historyHeadVersion } = getHistory();
  if (redoStack.length === 0) return;

  const entry = redoStack[redoStack.length - 1];
  const newRedo = redoStack.slice(0, -1);
  const newUndo = [...undoStack, entry];

  applyEntry(entry, "redo");
  setHistory({
    undoStack: newUndo,
    redoStack: newRedo,
    historyHeadVersion: historyHeadVersion + 1,
  });
}
