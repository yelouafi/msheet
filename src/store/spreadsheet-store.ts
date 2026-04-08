import { create } from "zustand";
import type { CellCoord, CellData, CellFormat, SelectionState, Worksheet } from "../engine/core/types";
import type { HistoryEntry } from "../engine/history";
import {
  SpreadsheetInteractionController,
  type InteractionState,
  type EditorSurface,
  type KeyboardTarget,
  type KeyInput,
  type PointerMode,
} from "../engine/InteractionController";
import { SpreadsheetSession, type SessionState } from "../engine/SpreadsheetSession";
import {
  SpreadsheetEngine,
  type SpreadsheetClipboard,
  type SpreadsheetClipboardPayload,
  type PersistenceAdapter,
  type SpreadsheetState,
} from "../engine/SpreadsheetEngine";
import { loadState, debouncedSave } from "./persistence";

// ---------------------------------------------------------------------------
// Store interface — kept identical so UI components don't change
// ---------------------------------------------------------------------------
export interface SpreadsheetStore {
  // Data
  sheets: Record<string, Worksheet>;
  sheetOrder: string[];
  activeSheetId: string;
  config: { rows: number; cols: number };

  // Selection
  selection: SelectionState;
  editingCell: CellCoord | null;
  editingSheetId: string | null;
  editValue: string;
  editCursorPos: number;

  // Formula click/arrow-to-insert state
  formulaRefAnchor: CellCoord | null;
  formulaRefCurrent: CellCoord | null;
  formulaRefSheetId: string | null;
  formulaRefInsertPos: number;
  formulaRefLength: number;

  // History
  undoStack: HistoryEntry[];
  redoStack: HistoryEntry[];

  // Clipboard
  clipboard: SpreadsheetClipboard | null;
  clipboardMode: "copy" | "cut" | null;
  showClipboardOverlay: boolean;

  // Headless interaction state
  keyboardTarget: KeyboardTarget;
  pointerMode: PointerMode;
  editorSelectionStart: number;
  editorSelectionEnd: number;

  // Cell actions
  setCellInput: (row: number, col: number, input: string) => void;
  clearSelectedCells: () => void;
  formatSelectedCells: (format: Partial<CellFormat>) => void;

  // Selection actions
  setActiveCell: (coord: CellCoord) => void;
  setSelection: (anchor: CellCoord, extent: CellCoord) => void;
  extendSelection: (extent: CellCoord) => void;
  autofillSelectionTo: (coord: CellCoord) => void;

  // Editing actions
  startEditing: (initialValue?: string) => void;
  setEditValue: (value: string) => void;
  setEditCursorPos: (pos: number) => void;
  setEditorSelection: (start: number, end?: number) => void;
  commitEdit: () => void;
  cancelEdit: () => void;
  focusGrid: () => void;
  focusEditor: (start?: number, end?: number) => void;
  insertText: (text: string) => void;
  handleGridKey: (input: KeyInput) => boolean;
  handleEditorKey: (input: KeyInput, surface: EditorSurface) => boolean;
  pointerDownOnCell: (coord: CellCoord, shift?: boolean) => void;
  pointerMoveToCell: (coord: CellCoord) => void;
  pointerUp: () => void;
  doubleClickCell: (coord: CellCoord) => void;

  // Formula ref insertion
  isFormulaMode: () => boolean;
  isAtRefInsertPoint: () => boolean;
  insertFormulaRef: (coord: CellCoord) => void;
  extendFormulaRef: (coord: CellCoord) => void;
  moveFormulaRef: (dRow: number, dCol: number, extend: boolean) => void;
  finishFormulaRef: () => void;

  // Sheet actions
  addSheet: () => void;
  removeSheet: (sheetId: string) => void;
  renameSheet: (sheetId: string, name: string) => void;
  setActiveSheet: (sheetId: string) => void;

  // Resize actions
  setColumnWidth: (col: number, width: number) => void;
  setRowHeight: (row: number, height: number) => void;

  // Clipboard actions
  copy: () => void;
  cut: () => void;
  paste: () => void;
  dismissClipboardOverlay: () => void;
  copySelectionAsTSV: () => string;
  getClipboardPayload: () => SpreadsheetClipboardPayload | null;
  pasteText: (text: string) => void;
  pasteClipboardPayload: (payload: SpreadsheetClipboardPayload) => void;

  // History actions
  undo: () => void;
  redo: () => void;

  // Helpers
  getActiveSheet: () => Worksheet;
  getCellData: (sheetId: string, row: number, col: number) => CellData | undefined;
}

// ---------------------------------------------------------------------------
// localStorage persistence adapter
// ---------------------------------------------------------------------------
const localStorageAdapter: PersistenceAdapter = {
  load: loadState,
  save: debouncedSave,
};

interface RuntimeOptions {
  persistence: PersistenceAdapter | null;
  rows?: number;
  cols?: number;
}

function createRuntime(options: RuntimeOptions) {
  const engine = new SpreadsheetEngine({
    persistence: options.persistence,
    rows: options.rows,
    cols: options.cols,
  });
  const session = new SpreadsheetSession(engine);
  const interaction = new SpreadsheetInteractionController(session);
  return { engine, session, interaction };
}

// ---------------------------------------------------------------------------
// Shared engine instance
// ---------------------------------------------------------------------------
let { engine, session, interaction } = createRuntime({
  persistence: localStorageAdapter,
});

let syncStoreState: ((partial: Partial<SpreadsheetStore>) => void) | null = null;
let detachRuntimeListeners = () => {};

function runtimeSnapshot(): SpreadsheetState & SessionState & InteractionState {
  return {
    ...engine.getState(),
    ...session.getState(),
    ...interaction.getState(),
  };
}

function attachRuntimeListeners(set: (partial: Partial<SpreadsheetStore>) => void) {
  detachRuntimeListeners();
  const unsubscribers = [
    engine.subscribe(() => set(engine.getState())),
    session.subscribe(() => set(session.getState())),
    interaction.subscribe(() => set(interaction.getState())),
  ];
  detachRuntimeListeners = () => {
    for (const unsubscribe of unsubscribers) unsubscribe();
  };
}

export function resetSpreadsheetStore(options: Partial<RuntimeOptions> = {}): void {
  detachRuntimeListeners();
  ({ engine, session, interaction } = createRuntime({
    persistence: options.persistence ?? null,
    rows: options.rows,
    cols: options.cols,
  }));

  if (syncStoreState) {
    attachRuntimeListeners(syncStoreState);
    useSpreadsheetStore.setState(runtimeSnapshot());
  }
}

// Re-export for direct access if needed
export { engine };
export { session };
export { interaction };

// ---------------------------------------------------------------------------
// Zustand store — thin wrapper that syncs from engine state
// ---------------------------------------------------------------------------
export const useSpreadsheetStore = create<SpreadsheetStore>((set, _get) => {
  syncStoreState = set;
  attachRuntimeListeners(set);

  return {
    // Spread current engine state as initial values
    ...runtimeSnapshot(),

    // Delegate every action to engine
    setCellInput: (row, col, input) => engine.setCellInput(row, col, input),
    clearSelectedCells: () => engine.clearSelectedCells(),
    formatSelectedCells: (format) => engine.formatSelectedCells(format),

    setActiveCell: (coord) => {
      session.setActiveCell(coord);
      interaction.focusGrid();
    },
    setSelection: (anchor, extent) => session.setSelection(anchor, extent),
    extendSelection: (extent) => session.extendSelection(extent),
    autofillSelectionTo: (coord) => engine.autofillSelectionTo(coord),

    startEditing: (initialValue?) => {
      session.startEditing(initialValue);
      interaction.focusEditor();
    },
    setEditValue: (value) => session.setEditValue(value),
    setEditCursorPos: (pos) => session.setEditorSelection(pos, pos),
    setEditorSelection: (start, end) => session.setEditorSelection(start, end),
    commitEdit: () => session.commitEdit(),
    cancelEdit: () => session.cancelEdit(),
    focusGrid: () => interaction.focusGrid(),
    focusEditor: (start, end) => interaction.focusEditor(start, end),
    insertText: (text) => session.insertText(text),
    handleGridKey: (input) => interaction.handleGridKey(input),
    handleEditorKey: (input, surface) => interaction.handleEditorKey(input, surface),
    pointerDownOnCell: (coord, shift) => interaction.pointerDownOnCell(coord, shift),
    pointerMoveToCell: (coord) => interaction.pointerMoveToCell(coord),
    pointerUp: () => interaction.pointerUp(),
    doubleClickCell: (coord) => {
      session.doubleClickCell(coord);
      interaction.focusEditor();
    },

    isFormulaMode: () => engine.isFormulaMode(),
    isAtRefInsertPoint: () => engine.isAtRefInsertPoint(),
    insertFormulaRef: (coord) => session.insertFormulaRef(coord),
    extendFormulaRef: (coord) => session.extendFormulaRef(coord),
    moveFormulaRef: (dRow, dCol, extend) => session.moveFormulaRef(dRow, dCol, extend),
    finishFormulaRef: () => session.finishFormulaRef(),

    addSheet: () => engine.addSheet(),
    removeSheet: (sheetId) => engine.removeSheet(sheetId),
    renameSheet: (sheetId, name) => engine.renameSheet(sheetId, name),
    setActiveSheet: (sheetId) => engine.setActiveSheet(sheetId),

    setColumnWidth: (col, width) => engine.setColumnWidth(col, width),
    setRowHeight: (row, height) => engine.setRowHeight(row, height),

    copy: () => engine.copy(),
    cut: () => engine.cut(),
    paste: () => engine.paste(),
    dismissClipboardOverlay: () => engine.dismissClipboardOverlay(),
    copySelectionAsTSV: () => engine.copySelectionAsTSV(),
    getClipboardPayload: () => engine.getClipboardPayload(),
    pasteText: (text) => engine.pasteText(text),
    pasteClipboardPayload: (payload) => engine.pasteClipboardPayload(payload),

    undo: () => engine.undo(),
    redo: () => engine.redo(),

    getActiveSheet: () => engine.getActiveSheet(),
    getCellData: (sheetId, row, col) => engine.getCellData(sheetId, row, col),
  };
});
