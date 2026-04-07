import { create } from "zustand";
import type { CellCoord, CellData, CellFormat, SelectionState, Worksheet } from "../core/types";
import { cellKey, coordToLabel } from "../core/cell-address";
import { DEFAULT_COLS, DEFAULT_ROWS } from "../config";
import { parseInput, recalculate } from "./recalc";
import { withHistory, undo as undoFn, redo as redoFn, HistoryEntry } from "./history";
import { createSelection, getSelectionBounds, iterateSelection } from "../selection/selection-model";
import { loadState, debouncedSave, PersistedState } from "./persistence";

export interface SpreadsheetStore {
  // Data
  sheets: Record<string, Worksheet>;
  sheetOrder: string[];
  activeSheetId: string;
  config: { rows: number; cols: number };

  // Selection
  selection: SelectionState;
  editingCell: CellCoord | null;
  editingSheetId: string | null; // sheet where the cell being edited lives
  editValue: string;
  editCursorPos: number;

  // Formula click/arrow-to-insert state
  formulaRefAnchor: CellCoord | null; // the anchor cell of the current ref insertion
  formulaRefCurrent: CellCoord | null; // the current cell (for arrow key navigation)
  formulaRefSheetId: string | null; // sheet where the current formula ref anchor lives
  formulaRefInsertPos: number; // where in editValue the ref text was inserted
  formulaRefLength: number; // length of the inserted ref text (so we can replace on drag/arrow)

  // History
  undoStack: HistoryEntry[];
  redoStack: HistoryEntry[];

  // Clipboard
  clipboard: { cells: Record<string, CellData>; bounds: { topLeft: CellCoord; bottomRight: CellCoord } } | null;
  clipboardMode: "copy" | "cut" | null;

  // Cell actions
  setCellInput: (row: number, col: number, input: string) => void;
  clearSelectedCells: () => void;
  formatSelectedCells: (format: Partial<CellFormat>) => void;

  // Selection actions
  setActiveCell: (coord: CellCoord) => void;
  setSelection: (anchor: CellCoord, extent: CellCoord) => void;
  extendSelection: (extent: CellCoord) => void;

  // Editing actions
  startEditing: (initialValue?: string) => void;
  setEditValue: (value: string) => void;
  setEditCursorPos: (pos: number) => void;
  commitEdit: () => void;
  cancelEdit: () => void;

  // Formula ref insertion (click/arrow-to-insert cell references)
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

  // History actions
  undo: () => void;
  redo: () => void;

  // Helpers
  getActiveSheet: () => Worksheet;
  getCellData: (sheetId: string, row: number, col: number) => CellData | undefined;
}

function createSheet(id: string, name: string): Worksheet {
  return { id, name, cells: {}, columnWidths: {}, rowHeights: {} };
}

let sheetCounter = 0;
function nextSheetId(): string {
  return `sheet_${++sheetCounter}`;
}

function initState(): Pick<SpreadsheetStore, "sheets" | "sheetOrder" | "activeSheetId"> {
  const persisted = loadState();
  if (persisted) {
    // Re-parse all formulas and recalculate
    for (const sheet of Object.values(persisted.sheets)) {
      for (const cell of Object.values(sheet.cells)) {
        parseInput(cell as CellData);
      }
    }
    recalculate(persisted.sheets as Record<string, Worksheet>, persisted.sheetOrder);
    // Set counter to avoid id collisions
    sheetCounter = persisted.sheetOrder.length;
    return persisted as Pick<SpreadsheetStore, "sheets" | "sheetOrder" | "activeSheetId">;
  }

  const id = nextSheetId();
  const sheet = createSheet(id, "Sheet1");
  return {
    sheets: { [id]: sheet },
    sheetOrder: [id],
    activeSheetId: id,
  };
}

function persistState(state: SpreadsheetStore): void {
  const data: PersistedState = {
    sheets: state.sheets,
    sheetOrder: state.sheetOrder,
    activeSheetId: state.activeSheetId,
  };
  debouncedSave(data);
}

export const useSpreadsheetStore = create<SpreadsheetStore>((set, get) => {
  const initial = initState();

  function doRecalc(): void {
    const { sheets, sheetOrder } = get();
    recalculate(sheets, sheetOrder);
  }

  /** Build a cell label, prefixed with sheet name if on a different sheet than the one being edited */
  function makeRefLabel(coord: CellCoord, refSheetId: string): string {
    const { editingSheetId, sheets } = get();
    const label = coordToLabel(coord);
    if (editingSheetId && refSheetId !== editingSheetId) {
      return `${sheets[refSheetId].name}!${label}`;
    }
    return label;
  }

  /** Build a range label like "A1:B3" or "Sheet2!A1:B3" */
  function makeRangeLabel(anchor: CellCoord, end: CellCoord, refSheetId: string): string {
    const { editingSheetId, sheets } = get();
    const prefix = (editingSheetId && refSheetId !== editingSheetId) ? `${sheets[refSheetId].name}!` : "";
    return `${prefix}${coordToLabel(anchor)}:${coordToLabel(end)}`;
  }

  function withUndoHistory(action: () => void): void {
    withHistory(
      () => get().sheets,
      () => ({ undoStack: get().undoStack, redoStack: get().redoStack }),
      (h) => set(h),
      (sheets) => set({ sheets }),
      action,
    );
  }

  return {
    ...initial,
    config: { rows: DEFAULT_ROWS, cols: DEFAULT_COLS },
    selection: createSelection({ row: 0, col: 0 }),
    editingCell: null,
    editingSheetId: null,
    editValue: "",
    editCursorPos: 0,
    formulaRefAnchor: null,
    formulaRefCurrent: null,
    formulaRefSheetId: null,
    formulaRefInsertPos: 0,
    formulaRefLength: 0,
    undoStack: [],
    redoStack: [],
    clipboard: null,
    clipboardMode: null,

    setCellInput(row, col, input) {
      withUndoHistory(() => {
        const { sheets, activeSheetId } = get();
        const sheet = sheets[activeSheetId];
        const key = cellKey(row, col);

        if (input.trim() === "") {
          delete sheet.cells[key];
        } else {
          const cell: CellData = sheet.cells[key] ?? { input: "", value: null };
          cell.input = input;
          parseInput(cell);
          sheet.cells[key] = cell;
        }

        doRecalc();
        set({ sheets: { ...sheets } });
      });
      persistState(get());
    },

    clearSelectedCells() {
      withUndoHistory(() => {
        const { sheets, activeSheetId, selection } = get();
        const sheet = sheets[activeSheetId];
        for (const coord of iterateSelection(selection)) {
          const key = cellKey(coord.row, coord.col);
          if (sheet.cells[key]) {
            // Preserve formatting, clear content
            const cell = sheet.cells[key];
            sheet.cells[key] = { ...cell, input: "", value: null, formula: undefined };
          }
        }
        doRecalc();
        set({ sheets: { ...sheets } });
      });
      persistState(get());
    },

    formatSelectedCells(format) {
      withUndoHistory(() => {
        const { sheets, activeSheetId, selection } = get();
        const sheet = sheets[activeSheetId];
        for (const coord of iterateSelection(selection)) {
          const key = cellKey(coord.row, coord.col);
          if (!sheet.cells[key]) {
            sheet.cells[key] = { input: "", value: null };
          }
          sheet.cells[key].format = { ...sheet.cells[key].format, ...format };
        }
        set({ sheets: { ...sheets } });
      });
      persistState(get());
    },

    setActiveCell(coord) {
      set({
        selection: createSelection(coord),
        editingCell: null,
      });
    },

    setSelection(anchor, extent) {
      set({
        selection: {
          activeCell: anchor,
          ranges: [{ start: anchor, end: extent }],
        },
      });
    },

    extendSelection(extent) {
      const { selection } = get();
      const lastRange = selection.ranges[selection.ranges.length - 1];
      const newRange = { ...lastRange, end: extent };
      set({
        selection: {
          ...selection,
          ranges: [...selection.ranges.slice(0, -1), newRange],
        },
      });
    },

    startEditing(initialValue) {
      const { selection, sheets, activeSheetId } = get();
      const { activeCell } = selection;
      const sheet = sheets[activeSheetId];
      const cell = sheet.cells[cellKey(activeCell.row, activeCell.col)];
      const value = initialValue ?? cell?.input ?? "";
      set({
        editingCell: activeCell,
        editingSheetId: activeSheetId,
        editValue: value,
        editCursorPos: value.length,
        formulaRefAnchor: null,
        formulaRefCurrent: null,
        formulaRefSheetId: null,
        formulaRefInsertPos: 0,
        formulaRefLength: 0,
      });
    },

    setEditValue(value) {
      set({ editValue: value });
    },

    setEditCursorPos(pos) {
      set({ editCursorPos: pos });
    },

    commitEdit() {
      const { editingCell, editValue, editingSheetId, activeSheetId } = get();
      if (!editingCell) return;
      const targetSheet = editingSheetId ?? activeSheetId;
      // Switch back to editing sheet so setCellInput writes to the correct sheet
      if (targetSheet !== activeSheetId) {
        set({ activeSheetId: targetSheet });
      }
      get().setCellInput(editingCell.row, editingCell.col, editValue);
      set({
        editingCell: null,
        editingSheetId: null,
        editValue: "",
        selection: createSelection(editingCell),
        formulaRefAnchor: null,
        formulaRefCurrent: null,
        formulaRefSheetId: null,
      });
    },

    cancelEdit() {
      const { editingSheetId, activeSheetId } = get();
      const targetSheet = editingSheetId ?? activeSheetId;
      set({
        activeSheetId: targetSheet,
        editingCell: null,
        editingSheetId: null,
        editValue: "",
        formulaRefAnchor: null,
        formulaRefCurrent: null,
        formulaRefSheetId: null,
      });
    },

    isFormulaMode() {
      const { editingCell, editValue } = get();
      return editingCell !== null && editValue.trimStart().startsWith("=");
    },

    isAtRefInsertPoint() {
      const { editValue, editCursorPos, formulaRefAnchor } = get();
      // If we're already navigating a ref, stay in ref mode
      if (formulaRefAnchor) return true;
      // Only trigger when cursor is at the very end of the formula
      if (editCursorPos !== editValue.length) return false;
      if (editValue.length === 0) return false;
      const lastChar = editValue[editValue.length - 1];
      return "=+-*/(&,><:".includes(lastChar);
    },

    insertFormulaRef(coord) {
      const { editValue, editCursorPos, activeSheetId } = get();
      const label = makeRefLabel(coord, activeSheetId);
      const pos = editCursorPos;

      const before = editValue.slice(0, pos);
      const after = editValue.slice(pos);

      // Replace any partial ref/text at cursor
      const partialMatch = before.match(/[\w$]*$/);
      const partialLen = partialMatch ? partialMatch[0].length : 0;

      const newBefore = before.slice(0, before.length - partialLen);
      const newValue = newBefore + label + after;
      const newCursorPos = newBefore.length + label.length;

      set({
        editValue: newValue,
        editCursorPos: newCursorPos,
        formulaRefAnchor: coord,
        formulaRefCurrent: coord,
        formulaRefSheetId: activeSheetId,
        formulaRefInsertPos: newBefore.length,
        formulaRefLength: label.length,
      });
    },

    extendFormulaRef(coord) {
      const { formulaRefAnchor, formulaRefSheetId, formulaRefInsertPos, formulaRefLength, editValue, activeSheetId } = get();
      if (!formulaRefAnchor) return;

      const refSheet = formulaRefSheetId ?? activeSheetId;
      const anchor = formulaRefAnchor;
      let refText: string;
      if (anchor.row === coord.row && anchor.col === coord.col) {
        refText = makeRefLabel(anchor, refSheet);
      } else {
        refText = makeRangeLabel(anchor, coord, refSheet);
      }

      const before = editValue.slice(0, formulaRefInsertPos);
      const after = editValue.slice(formulaRefInsertPos + formulaRefLength);
      const newValue = before + refText + after;

      set({
        editValue: newValue,
        editCursorPos: formulaRefInsertPos + refText.length,
        formulaRefCurrent: coord,
        formulaRefLength: refText.length,
      });
    },

    moveFormulaRef(dRow, dCol, extend) {
      const state = get();
      const { formulaRefCurrent, formulaRefAnchor, editingCell, config, activeSheetId } = state;

      // Determine the cell to move from
      const from = formulaRefCurrent ?? editingCell!;
      const newRow = Math.max(0, Math.min(config.rows - 1, from.row + dRow));
      const newCol = Math.max(0, Math.min(config.cols - 1, from.col + dCol));
      const target = { row: newRow, col: newCol };

      if (!formulaRefAnchor) {
        // First arrow press — insert a new ref
        state.insertFormulaRef(target);
      } else if (extend) {
        // Shift+arrow — extend to range
        state.extendFormulaRef(target);
      } else {
        // Move the entire ref (replace anchor)
        const { formulaRefInsertPos, formulaRefLength, editValue, formulaRefSheetId } = state;
        const refSheet = formulaRefSheetId ?? activeSheetId;
        const label = makeRefLabel(target, refSheet);
        const before = editValue.slice(0, formulaRefInsertPos);
        const after = editValue.slice(formulaRefInsertPos + formulaRefLength);
        const newValue = before + label + after;

        set({
          editValue: newValue,
          editCursorPos: formulaRefInsertPos + label.length,
          formulaRefAnchor: target,
          formulaRefCurrent: target,
          formulaRefLength: label.length,
        });
      }
    },

    finishFormulaRef() {
      set({ formulaRefAnchor: null, formulaRefCurrent: null, formulaRefSheetId: null });
    },

    addSheet() {
      const id = nextSheetId();
      const { sheets, sheetOrder } = get();
      const name = `Sheet${sheetOrder.length + 1}`;
      const sheet = createSheet(id, name);
      set({
        sheets: { ...sheets, [id]: sheet },
        sheetOrder: [...sheetOrder, id],
        activeSheetId: id,
        selection: createSelection({ row: 0, col: 0 }),
        editingCell: null,
      });
      persistState(get());
    },

    removeSheet(sheetId) {
      const { sheets, sheetOrder, activeSheetId } = get();
      if (sheetOrder.length <= 1) return; // Can't remove last sheet
      const newOrder = sheetOrder.filter((id) => id !== sheetId);
      const newSheets = { ...sheets };
      delete newSheets[sheetId];
      const newActive = activeSheetId === sheetId ? newOrder[0] : activeSheetId;
      set({
        sheets: newSheets,
        sheetOrder: newOrder,
        activeSheetId: newActive,
        selection: createSelection({ row: 0, col: 0 }),
        editingCell: null,
      });
      doRecalc();
      persistState(get());
    },

    renameSheet(sheetId, name) {
      const { sheets } = get();
      const sheet = sheets[sheetId];
      if (!sheet) return;
      sheet.name = name;
      set({ sheets: { ...sheets } });
      doRecalc();
      persistState(get());
    },

    setActiveSheet(sheetId) {
      if (get().isFormulaMode()) {
        // During formula editing, just switch the view — keep editing state
        set({ activeSheetId: sheetId });
      } else {
        set({
          activeSheetId: sheetId,
          selection: createSelection({ row: 0, col: 0 }),
          editingCell: null,
          editingSheetId: null,
        });
      }
    },

    setColumnWidth(col, width) {
      const { sheets, activeSheetId } = get();
      const sheet = sheets[activeSheetId];
      sheet.columnWidths[col] = Math.max(30, width);
      set({ sheets: { ...sheets } });
      persistState(get());
    },

    setRowHeight(row, height) {
      const { sheets, activeSheetId } = get();
      const sheet = sheets[activeSheetId];
      sheet.rowHeights[row] = Math.max(16, height);
      set({ sheets: { ...sheets } });
      persistState(get());
    },

    copy() {
      const { selection, sheets, activeSheetId } = get();
      const sheet = sheets[activeSheetId];
      const bounds = getSelectionBounds(selection);
      const cells: Record<string, CellData> = {};
      for (const coord of iterateSelection(selection)) {
        const key = cellKey(coord.row, coord.col);
        const cell = sheet.cells[key];
        if (cell) {
          // Store relative to selection origin
          const relKey = cellKey(coord.row - bounds.topLeft.row, coord.col - bounds.topLeft.col);
          cells[relKey] = { ...cell, format: cell.format ? { ...cell.format } : undefined };
        }
      }
      set({ clipboard: { cells, bounds }, clipboardMode: "copy" });
    },

    cut() {
      get().copy();
      set({ clipboardMode: "cut" });
    },

    paste() {
      const { clipboard, clipboardMode, selection, sheets, activeSheetId } = get();
      if (!clipboard) return;

      withUndoHistory(() => {
        const sheet = sheets[activeSheetId];
        const { activeCell } = selection;
        const { topLeft, bottomRight } = clipboard.bounds;
        const rows = bottomRight.row - topLeft.row + 1;
        const cols = bottomRight.col - topLeft.col + 1;

        for (let r = 0; r < rows; r++) {
          for (let c = 0; c < cols; c++) {
            const srcKey = cellKey(r, c);
            const dstKey = cellKey(activeCell.row + r, activeCell.col + c);
            const srcCell = clipboard.cells[srcKey];
            if (srcCell) {
              const newCell: CellData = { input: srcCell.input, value: null, format: srcCell.format ? { ...srcCell.format } : undefined };
              parseInput(newCell);
              sheet.cells[dstKey] = newCell;
            }
          }
        }

        // If cut, clear source cells
        if (clipboardMode === "cut") {
          const { topLeft: srcTL } = clipboard.bounds;
          for (let r = 0; r < rows; r++) {
            for (let c = 0; c < cols; c++) {
              const key = cellKey(srcTL.row + r, srcTL.col + c);
              delete sheet.cells[key];
            }
          }
          set({ clipboard: null, clipboardMode: null });
        }

        doRecalc();
        set({ sheets: { ...sheets } });
      });
      persistState(get());
    },

    undo() {
      undoFn(
        () => get().sheets,
        () => ({ undoStack: get().undoStack, redoStack: get().redoStack }),
        (h) => set(h),
        (sheets) => {
          // Re-parse and recalc after undo
          for (const sheet of Object.values(sheets)) {
            for (const cell of Object.values(sheet.cells)) {
              parseInput(cell);
            }
          }
          recalculate(sheets, get().sheetOrder);
          set({ sheets });
        },
      );
      persistState(get());
    },

    redo() {
      redoFn(
        () => get().sheets,
        () => ({ undoStack: get().undoStack, redoStack: get().redoStack }),
        (h) => set(h),
        (sheets) => {
          for (const sheet of Object.values(sheets)) {
            for (const cell of Object.values(sheet.cells)) {
              parseInput(cell);
            }
          }
          recalculate(sheets, get().sheetOrder);
          set({ sheets });
        },
      );
      persistState(get());
    },

    getActiveSheet() {
      const { sheets, activeSheetId } = get();
      return sheets[activeSheetId];
    },

    getCellData(sheetId, row, col) {
      return get().sheets[sheetId]?.cells[cellKey(row, col)];
    },
  };
});
