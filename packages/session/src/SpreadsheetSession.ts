import {isFormulaInput} from "@msheet/formula-language";
import type { SpreadsheetClipboard } from "./clipboard";
import {
  ClipboardSessionFacet,
  type SpreadsheetClipboardSessionApi,
} from "./clipboard-session";
import { createSelection } from "@msheet/core/selection";
import type {
  CellCoord,
  SelectionState,
} from "@msheet/core/types";
import type {
  DataValidationMessageCode,
  SpreadsheetEngine,
  WorkbookHistoryCheckpoint,
  WorkbookDocument,
} from "@msheet/workbook";
import type {
  DataValidationSourceError,
} from "@msheet/data-validation";
import {
  type HistoryEntry,
  type HistoryState,
  withHistory,
  withHistoryResult,
  withHistoryResultAsync,
  undo as undoHistory,
  redo as redoHistory,
} from "./history";
import {
  SheetSessionFacet,
  type SheetSessionStatePatch,
  type SpreadsheetSheetsSessionApi,
} from "./sheet-session";
import {
  SheetObjectSessionFacet,
  type SpreadsheetSheetObjectSessionApi,
} from "./sheet-object-session";
import {
  SelectionSessionFacet,
  type SpreadsheetSelectionSessionApi,
} from "./selection-session";
import {
  StructuralSessionFacet,
  type SpreadsheetStructuralSessionApi,
} from "./structural-session";
import {
  PivotTableSessionFacet,
  type SpreadsheetPivotTableSessionApi,
} from "./pivot-table-session";
import { PivotTableCommandQueue } from "./pivot-table-command-queue";
import {
  type SpreadsheetDataValidationFeedbackReadModel,
} from "./legacy-data-validation-read-models";

export interface SessionState {
  activeSheetId: string;
  selection: SelectionState;
  editingCell: CellCoord | null;
  editingSheetId: string | null;
  editValue: string;
  editValidationError: string | null;
  editValidationMessageCode: DataValidationMessageCode | null;
  editValidationSourceError: DataValidationSourceError | null;
  dataValidationFeedback: SpreadsheetDataValidationFeedbackReadModel | null;
  editCursorPos: number;
  undoStack: HistoryEntry[];
  redoStack: HistoryEntry[];
  historyHeadVersion: number;
  clipboard: SpreadsheetClipboard | null;
  clipboardMode: "copy" | "cut" | null;
  clipboardOverlayVisible: boolean;
  editorSelectionStart: number;
  editorSelectionEnd: number;
  selectedSheetObjectId: string | null;
}

export type SessionListener = () => void;

interface SessionFacets {
  clipboard: SpreadsheetClipboardSessionApi;
  pivotTables: SpreadsheetPivotTableSessionApi;
  selection: SelectionSessionFacet;
  sheetObjects: SpreadsheetSheetObjectSessionApi;
  sheets: SpreadsheetSheetsSessionApi;
  structural: SpreadsheetStructuralSessionApi;
}

export interface SpreadsheetSessionOptions {
  /**
   * Reports subscriber failures without aborting a committed session command.
   * Every subscriber is still invoked, even if this reporter throws.
   * Hosts own logging; omitting this callback leaves reporting disabled.
   */
  onListenerError?: (error: unknown) => void;
}

/**
 * Headless interaction session layered on top of the document engine.
 * Tracks selection, editing state, clipboard state, and history.
 */
export class SpreadsheetSession {
  private state: SessionState;
  private listeners = new Set<SessionListener>();
  private asyncDocumentHistoryDepth = 0;
  private asyncHistoryHeadSnapshot: WorkbookHistoryCheckpoint | undefined;
  private readonly onListenerError: (error: unknown) => void;
  readonly clipboard: SpreadsheetClipboardSessionApi;
  readonly pivotTables: SpreadsheetPivotTableSessionApi;
  readonly selection: SpreadsheetSelectionSessionApi;
  private readonly selectionFacet: SelectionSessionFacet;
  readonly sheetObjects: SpreadsheetSheetObjectSessionApi;
  readonly sheets: SpreadsheetSheetsSessionApi;
  readonly structural: SpreadsheetStructuralSessionApi;

  /**
   * Creates a session bound to a spreadsheet engine instance.
   */
  constructor(
    private readonly engine: SpreadsheetEngine,
    options: SpreadsheetSessionOptions = {},
  ) {
    this.onListenerError = options.onListenerError ?? (() => {});
    const initialDocument = this.engine.getState();
    const initialSheetId = initialDocument.sheetOrder.find(
      (sheetId) => initialDocument.sheets[sheetId]?.visibility !== "hidden",
    ) ?? initialDocument.sheetOrder[0];
    this.state = {
      activeSheetId: initialSheetId,
      selection: createSelection({ row: 0, col: 0 }),
      editingCell: null,
      editingSheetId: null,
      editValue: "",
      editValidationError: null,
      editValidationMessageCode: null,
      editValidationSourceError: null,
      dataValidationFeedback: null,
      editCursorPos: 0,
      undoStack: [],
      redoStack: [],
      historyHeadVersion: 0,
      clipboard: null,
      clipboardMode: null,
      clipboardOverlayVisible: false,
      editorSelectionStart: 0,
      editorSelectionEnd: 0,
      selectedSheetObjectId: null,
    };
    const facets = this.createSessionFacets();
    this.clipboard = facets.clipboard;
    this.pivotTables = facets.pivotTables;
    this.selectionFacet = facets.selection;
    this.selection = facets.selection;
    this.sheetObjects = facets.sheetObjects;
    this.sheets = facets.sheets;
    this.structural = facets.structural;

    this.engine.subscribe(() => this.syncWithEngine());
    this.syncWithEngine();
  }

  private createSessionFacets(): SessionFacets {
    const pivotCommandQueue = new PivotTableCommandQueue(
      () => this.notify(),
    );
    let selection: SelectionSessionFacet;
    const clipboard = new ClipboardSessionFacet({
      engine: this.engine,
      buildSelectionState: (anchor, extent) => selection.internal.buildState(anchor, extent),
      getState: () => this.state,
      setState: (partial) => this.set(partial),
      withDocumentHistory: (action) => this.withDocumentHistory(action),
      withDocumentHistoryResult: (action, shouldRecord) =>
        this.withDocumentHistoryResult(action, shouldRecord),
      setDataValidationFeedback: (warning) => this.set({
        dataValidationFeedback: warning
          ? {
              kind: warning.code === "dataValidationWarning" ? "warning" : "error",
              message: warning.message,
              sheetId: warning.sheetId,
              coord: { ...warning.coord },
              ...(warning.messageCode ? { messageCode: warning.messageCode } : {}),
              ...(warning.sourceError ? { sourceError: warning.sourceError } : {}),
            }
          : null,
      }),
    });
    const sheetObjects = new SheetObjectSessionFacet({
      buildSelectionState: (anchor, extent, sheetId) =>
        selection.internal.buildState(anchor, extent, sheetId),
      engine: this.engine,
      dismissClipboardOverlay: () => this.dismissClipboardOverlay(),
      getState: () => this.state,
      notify: () => this.notify(),
      pivotCommandQueue,
      resetEditingState: (sheetId) => this.resetEditingState(sheetId),
      setState: (partial) => this.set(partial),
      withDocumentHistory: (action) => this.withDocumentHistory(action),
      withDocumentHistoryResult: (action, shouldRecord) =>
        this.withDocumentHistoryResult(action, shouldRecord),
      withDocumentHistoryResultAsync: (action, shouldRecord) =>
        this.withDocumentHistoryResultAsync(action, shouldRecord),
    });
    selection = new SelectionSessionFacet({
      engine: this.engine,
      getState: () => this.state,
      setState: (partial) => this.set(partial),
    });
    const sheets = new SheetSessionFacet({
      engine: this.engine,
      buildSelectionState: (anchor, extent, sheetId) =>
        selection.internal.buildState(anchor, extent, sheetId),
      isFormulaMode: () => this.state.editingCell !== null && isFormulaInput(this.state.editValue),
      resetEditingState: (sheetId): SheetSessionStatePatch =>
        this.resetEditingState(sheetId),
      setState: (partial) => this.set(partial),
    });
    const structural = new StructuralSessionFacet({
      engine: this.engine,
      dismissClipboardOverlay: () => this.dismissClipboardOverlay(),
      getState: () => this.state,
      withDocumentHistoryResult: (action, shouldRecord) =>
        this.withDocumentHistoryResult(action, shouldRecord),
    });
    const pivotTables = new PivotTableSessionFacet({
      engine: this.engine,
      buildSelectionState: (anchor, extent, sheetId) =>
        selection.internal.buildState(anchor, extent, sheetId),
      dismissClipboardOverlay: () => this.dismissClipboardOverlay(),
      getState: () => this.state,
      notify: () => this.notify(),
      pivotCommandQueue,
      resetEditingState: (sheetId) => this.resetEditingState(sheetId),
      resolveSelectionCoord: (coord, sheetId) =>
        selection.internal.resolveCoord(coord, sheetId),
      setState: (partial) => this.set(partial),
      withDocumentHistory: (action) => this.withDocumentHistory(action),
      withDocumentHistoryResult: (action, shouldRecord) =>
        this.withDocumentHistoryResult(action, shouldRecord),
      withDocumentHistoryResultAsync: (action, shouldRecord) =>
        this.withDocumentHistoryResultAsync(action, shouldRecord),
    });
    return {
      clipboard,
      pivotTables,
      selection,
      sheetObjects,
      sheets,
      structural,
    };
  }

  /**
   * Returns the current session state.
   */
  getState(): SessionState {
    return this.state;
  }

  /**
   * Registers a listener that fires when session state changes.
   */
  subscribe(listener: SessionListener): () => void {
    this.listeners.add(listener);
    return () => this.listeners.delete(listener);
  }

  /** Returns a detached, format-neutral document for a host-owned adapter. */
  createWorkbookDocument(): WorkbookDocument {
    return this.engine.createWorkbookDocument();
  }

  private notify(): void {
    for (const listener of this.listeners) {
      try {
        listener();
      } catch (error) {
        try {
          this.onListenerError(error);
        } catch {
          // Reporting is host-owned and observational. A failing reporter must
          // not interrupt subscribers or trigger another host side effect.
        }
      }
    }
  }

  private dismissClipboardOverlay(): void {
    this.clipboard.dismissOverlay();
  }

  private set(partial: Partial<SessionState>): void {
    const next = { ...this.state, ...partial };
    if (shallowEqualSessionState(next, this.state)) return;
    this.state = next;
    this.notify();
  }

  private getHistoryState(): HistoryState {
    return {
      undoStack: this.state.undoStack,
      redoStack: this.state.redoStack,
      historyHeadVersion: this.state.historyHeadVersion,
    };
  }

  private setHistoryState(partial: Partial<HistoryState>): void {
    this.set(partial);
  }

  private withDocumentHistory(action: () => void): void {
    withHistory(
      () => this.engine.captureDocumentHistoryCheckpoint(),
      () => this.getHistoryState(),
      (history) => this.setHistoryState(history),
      action,
    );
    this.captureAsyncHistoryHeadSnapshot();
  }

  private withDocumentHistoryResult<T>(
    action: () => T,
    shouldRecord?: (result: T) => boolean,
  ): T {
    const result = withHistoryResult(
      () => this.engine.captureDocumentHistoryCheckpoint(),
      () => this.getHistoryState(),
      (history) => this.setHistoryState(history),
      action,
      shouldRecord,
    );
    this.captureAsyncHistoryHeadSnapshot();
    return result;
  }

  private async withDocumentHistoryResultAsync<T>(
    action: () => Promise<T>,
    shouldRecord?: (result: T) => boolean,
  ): Promise<T> {
    if (this.asyncDocumentHistoryDepth === 0) {
      this.asyncHistoryHeadSnapshot = undefined;
    }
    this.asyncDocumentHistoryDepth += 1;
    try {
      const result = await withHistoryResultAsync(
        () => this.engine.captureDocumentHistoryCheckpoint(),
        () => this.getHistoryState(),
        (history) => this.setHistoryState(history),
        action,
        shouldRecord,
        () => this.asyncHistoryHeadSnapshot,
      );
      this.captureAsyncHistoryHeadSnapshot();
      return result;
    } finally {
      this.asyncDocumentHistoryDepth -= 1;
      if (this.asyncDocumentHistoryDepth === 0) {
        this.asyncHistoryHeadSnapshot = undefined;
      }
    }
  }

  private captureAsyncHistoryHeadSnapshot(): void {
    if (this.asyncDocumentHistoryDepth > 0) {
      this.asyncHistoryHeadSnapshot = this.engine.captureDocumentHistoryCheckpoint();
    }
  }

  private syncWithEngine(): void {
    const document = this.engine.getState();
    const firstVisibleSheetId = document.sheetOrder.find(
      (sheetId) => document.sheets[sheetId]?.visibility !== "hidden",
    ) ?? document.sheetOrder[0];
    const activeSheet = document.sheets[this.state.activeSheetId];
    const nextActiveSheetId =
      activeSheet && activeSheet.visibility !== "hidden"
        ? this.state.activeSheetId
        : firstVisibleSheetId;

    const editingSheetMissing =
      this.state.editingSheetId !== null
      && (
        !document.sheets[this.state.editingSheetId]
        || document.sheets[this.state.editingSheetId]?.visibility === "hidden"
      );
    const selectedObject = this.state.selectedSheetObjectId
      ? document.sheetObjects[this.state.selectedSheetObjectId]
      : null;
    const selectedObjectInvalid = this.state.selectedSheetObjectId !== null
      && (
        !selectedObject
        || selectedObject.sheetId !== nextActiveSheetId
        || !document.sheets[selectedObject.sheetId]
      );

    if (editingSheetMissing) {
      this.set({
        activeSheetId: nextActiveSheetId,
        selection: this.selectionFacet.internal.buildState(
          { row: 0, col: 0 },
          { row: 0, col: 0 },
          nextActiveSheetId,
        ),
        editingCell: null,
        editingSheetId: null,
        editValue: "",
        editValidationError: null,
        editValidationMessageCode: null,
        editValidationSourceError: null,
        editCursorPos: 0,
        editorSelectionStart: 0,
        editorSelectionEnd: 0,
        selectedSheetObjectId: null,
      });
      return;
    }

    if (nextActiveSheetId !== this.state.activeSheetId) {
      this.set({
        activeSheetId: nextActiveSheetId,
        selection: this.selectionFacet.internal.buildState(
          { row: 0, col: 0 },
          { row: 0, col: 0 },
          nextActiveSheetId,
        ),
        selectedSheetObjectId: null,
      });
      return;
    }

    if (selectedObjectInvalid) {
      this.set({ selectedSheetObjectId: null });
      return;
    }

    if (!this.state.editingCell) {
      const visibleActiveCell = this.selectionFacet.internal.resolveCoord(
        this.state.selection.activeCell,
        nextActiveSheetId,
      );
      const selectionChanged =
        visibleActiveCell.row !== this.state.selection.activeCell.row
        || visibleActiveCell.col !== this.state.selection.activeCell.col;
      if (
        selectionChanged ||
        this.state.editorSelectionStart !== 0 ||
        this.state.editorSelectionEnd !== 0
      ) {
        this.set({
          ...(selectionChanged
            ? {
                selection: {
                  ...this.state.selection,
                  activeCell: visibleActiveCell,
                },
              }
            : {}),
          editorSelectionStart: 0,
          editorSelectionEnd: 0,
        });
      }
      return;
    }

    const length = this.state.editValue.length;
    let { editorSelectionStart, editorSelectionEnd, editCursorPos } = this.state;
    editorSelectionStart = Math.min(editorSelectionStart, length);
    editorSelectionEnd = Math.min(editorSelectionEnd, length);
    editCursorPos = Math.min(editCursorPos, length);

    if (editCursorPos !== editorSelectionEnd) {
      editorSelectionStart = editCursorPos;
      editorSelectionEnd = editCursorPos;
    }

    this.set({ editorSelectionStart, editorSelectionEnd, editCursorPos });
  }

  private resetEditingState(activeSheetId: string): Partial<SessionState> {
    return {
      activeSheetId,
      editingCell: null,
      editingSheetId: null,
      editValue: "",
      editValidationError: null,
      editValidationMessageCode: null,
      editValidationSourceError: null,
      dataValidationFeedback: null,
      editCursorPos: 0,
      editorSelectionStart: 0,
      editorSelectionEnd: 0,
    };
  }

  /** Restores the previous engine-owned checkpoint from session history. */
  undo(): void {
    undoHistory(
      () => this.getHistoryState(),
      (history) => this.setHistoryState(history),
      (entry, direction) => this.applyHistoryEntry(entry, direction),
    );
    this.captureAsyncHistoryHeadSnapshot();
    this.dismissClipboardOverlay();
  }

  /** Reapplies an engine-owned checkpoint that was previously undone. */
  redo(): void {
    redoHistory(
      () => this.getHistoryState(),
      (history) => this.setHistoryState(history),
      (entry, direction) => this.applyHistoryEntry(entry, direction),
    );
    this.captureAsyncHistoryHeadSnapshot();
    this.dismissClipboardOverlay();
  }

  private applyHistoryEntry(entry: HistoryEntry, direction: "undo" | "redo"): void {
    if (!this.engine.restoreHistoryCheckpoint(
      direction === "undo" ? entry.before : entry.after,
    )) {
      throw new Error("Workbook rejected its own document history checkpoint.");
    }
  }

}

function shallowEqualSessionState(a: SessionState, b: SessionState): boolean {
  return (
    a.activeSheetId === b.activeSheetId &&
    a.selection === b.selection &&
    a.editingCell === b.editingCell &&
    a.editingSheetId === b.editingSheetId &&
    a.editValue === b.editValue &&
    a.editValidationError === b.editValidationError &&
    a.editValidationMessageCode === b.editValidationMessageCode &&
    a.editValidationSourceError === b.editValidationSourceError &&
    a.dataValidationFeedback === b.dataValidationFeedback &&
    a.editCursorPos === b.editCursorPos &&
    a.undoStack === b.undoStack &&
    a.redoStack === b.redoStack &&
    a.historyHeadVersion === b.historyHeadVersion &&
    a.clipboard === b.clipboard &&
    a.clipboardMode === b.clipboardMode &&
    a.clipboardOverlayVisible === b.clipboardOverlayVisible &&
    a.editorSelectionStart === b.editorSelectionStart &&
    a.editorSelectionEnd === b.editorSelectionEnd &&
    a.selectedSheetObjectId === b.selectedSheetObjectId
  );
}
