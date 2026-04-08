import { create } from "zustand";
import type { CellCoord, CellData, CellFormat, SelectionState, Worksheet } from "../engine/core/types";
import type { HistoryEntry } from "../engine/history";
import {
  SpreadsheetEngine,
  type SpreadsheetClipboard,
  type SpreadsheetClipboardPayload,
  type PersistenceAdapter,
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
  commitEdit: () => void;
  cancelEdit: () => void;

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

// ---------------------------------------------------------------------------
// Shared engine instance
// ---------------------------------------------------------------------------
const engine = new SpreadsheetEngine({ persistence: localStorageAdapter });

// Re-export for direct access if needed
export { engine };

// ---------------------------------------------------------------------------
// Zustand store — thin wrapper that syncs from engine state
// ---------------------------------------------------------------------------
export const useSpreadsheetStore = create<SpreadsheetStore>((set, _get) => {
  // Sync engine state → Zustand whenever engine notifies
  engine.subscribe(() => {
    set(engine.getState());
  });

  return {
    // Spread current engine state as initial values
    ...engine.getState(),

    // Delegate every action to engine
    setCellInput: (row, col, input) => engine.setCellInput(row, col, input),
    clearSelectedCells: () => engine.clearSelectedCells(),
    formatSelectedCells: (format) => engine.formatSelectedCells(format),

    setActiveCell: (coord) => engine.setActiveCell(coord),
    setSelection: (anchor, extent) => engine.setSelection(anchor, extent),
    extendSelection: (extent) => engine.extendSelection(extent),
    autofillSelectionTo: (coord) => engine.autofillSelectionTo(coord),

    startEditing: (initialValue?) => engine.startEditing(initialValue),
    setEditValue: (value) => engine.setEditValue(value),
    setEditCursorPos: (pos) => engine.setEditCursorPos(pos),
    commitEdit: () => engine.commitEdit(),
    cancelEdit: () => engine.cancelEdit(),

    isFormulaMode: () => engine.isFormulaMode(),
    isAtRefInsertPoint: () => engine.isAtRefInsertPoint(),
    insertFormulaRef: (coord) => engine.insertFormulaRef(coord),
    extendFormulaRef: (coord) => engine.extendFormulaRef(coord),
    moveFormulaRef: (dRow, dCol, extend) => engine.moveFormulaRef(dRow, dCol, extend),
    finishFormulaRef: () => engine.finishFormulaRef(),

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
