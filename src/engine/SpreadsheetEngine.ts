import type {
  CellCoord,
  CellData,
  CellFormat,
  SelectionState,
  Worksheet,
} from "./core/types";
import { cellKey, coordToLabel } from "./core/cell-address";
import { DEFAULT_COLS, DEFAULT_ROWS } from "./config";
import { parseInput, recalculate } from "./recalc";
import {
  withHistory,
  undo as undoFn,
  redo as redoFn,
  HistoryEntry,
} from "./history";
import {
  createSelection,
  getSelectionBounds,
  iterateSelection,
} from "./selection/selection-model";
import {
  renameSheetRefsInFormula,
  serializeSheetName,
} from "./formula/sheet-names";
import {
  cellValueToClipboardText,
  cloneClipboard,
  cloneClipboardPayload,
  parseTSV,
  type SpreadsheetClipboard,
  type SpreadsheetClipboardPayload,
  stringifyTSV,
  translateFormulaReferences,
} from "./clipboard";
export type {
  SpreadsheetClipboard,
  SpreadsheetClipboardPayload,
} from "./clipboard";

// ---------------------------------------------------------------------------
// Persistence adapter interface — inject your own or use null for headless
// ---------------------------------------------------------------------------
export interface PersistenceAdapter {
  load(): PersistedState | null;
  save(state: PersistedState): void;
}

export interface PersistedState {
  sheets: Record<string, Worksheet>;
  sheetOrder: string[];
  activeSheetId: string;
}

// ---------------------------------------------------------------------------
// Engine options
// ---------------------------------------------------------------------------
export interface EngineOptions {
  persistence?: PersistenceAdapter | null;
  rows?: number;
  cols?: number;
}

// ---------------------------------------------------------------------------
// State snapshot (for Zustand or any subscriber)
// ---------------------------------------------------------------------------
export interface SpreadsheetState {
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

  // Formula ref insertion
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
}

// ---------------------------------------------------------------------------
// Listener type
// ---------------------------------------------------------------------------
export type Listener = () => void;

// ---------------------------------------------------------------------------
// SpreadsheetEngine — framework-agnostic, zero DOM deps
// ---------------------------------------------------------------------------
export class SpreadsheetEngine {
  private state: SpreadsheetState;
  private persistence: PersistenceAdapter | null;
  private listeners: Set<Listener> = new Set();
  private sheetCounter = 0;
  private saveTimer: ReturnType<typeof setTimeout> | null = null;

  constructor(options: EngineOptions = {}) {
    this.persistence = options.persistence ?? null;
    const rows = options.rows ?? DEFAULT_ROWS;
    const cols = options.cols ?? DEFAULT_COLS;

    const initial = this.initState();

    this.state = {
      ...initial,
      config: { rows, cols },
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
      showClipboardOverlay: false,
    };
  }

  // -----------------------------------------------------------------------
  // Subscribe / notify
  // -----------------------------------------------------------------------
  subscribe(listener: Listener): () => void {
    this.listeners.add(listener);
    return () => this.listeners.delete(listener);
  }

  private notify(): void {
    for (const fn of this.listeners) fn();
  }

  // -----------------------------------------------------------------------
  // State access
  // -----------------------------------------------------------------------
  getState(): SpreadsheetState {
    return this.state;
  }

  private set(partial: Partial<SpreadsheetState>): void {
    this.state = { ...this.state, ...partial };
    this.notify();
  }

  private dismissClipboardOverlayPatch(): Partial<SpreadsheetState> {
    return this.state.showClipboardOverlay ? { showClipboardOverlay: false } : {};
  }

  // -----------------------------------------------------------------------
  // Init helpers
  // -----------------------------------------------------------------------
  private nextSheetId(): string {
    return `sheet_${++this.sheetCounter}`;
  }

  private createSheet(id: string, name: string): Worksheet {
    return { id, name, cells: {}, columnWidths: {}, rowHeights: {} };
  }

  private initState(): Pick<SpreadsheetState, "sheets" | "sheetOrder" | "activeSheetId"> {
    const persisted = this.persistence?.load() ?? null;
    if (persisted) {
      for (const sheet of Object.values(persisted.sheets)) {
        for (const cell of Object.values(sheet.cells)) {
          parseInput(cell as CellData);
        }
      }
      recalculate(
        persisted.sheets as Record<string, Worksheet>,
        persisted.sheetOrder,
      );
      this.sheetCounter = persisted.sheetOrder.length;
      return persisted as Pick<SpreadsheetState, "sheets" | "sheetOrder" | "activeSheetId">;
    }

    const id = this.nextSheetId();
    const sheet = this.createSheet(id, "Sheet1");
    return {
      sheets: { [id]: sheet },
      sheetOrder: [id],
      activeSheetId: id,
    };
  }

  // -----------------------------------------------------------------------
  // Persistence
  // -----------------------------------------------------------------------
  private persistState(): void {
    if (!this.persistence) return;
    const { sheets, sheetOrder, activeSheetId } = this.state;
    const data: PersistedState = { sheets, sheetOrder, activeSheetId };
    if (this.saveTimer) clearTimeout(this.saveTimer);
    this.saveTimer = setTimeout(() => this.persistence!.save(data), 500);
  }

  // -----------------------------------------------------------------------
  // Recalc
  // -----------------------------------------------------------------------
  private doRecalc(): void {
    recalculate(this.state.sheets, this.state.sheetOrder);
  }

  // -----------------------------------------------------------------------
  // Undo helper
  // -----------------------------------------------------------------------
  private withUndoHistory(action: () => void): void {
    withHistory(
      () => this.state.sheets,
      () => ({
        undoStack: this.state.undoStack,
        redoStack: this.state.redoStack,
      }),
      (h) => this.set(h),
      action,
    );
  }

  // -----------------------------------------------------------------------
  // Ref label helpers
  // -----------------------------------------------------------------------
  private makeRefLabel(coord: CellCoord, refSheetId: string): string {
    const { editingSheetId, sheets } = this.state;
    const label = coordToLabel(coord);
    if (editingSheetId && refSheetId !== editingSheetId) {
      return `${serializeSheetName(sheets[refSheetId].name)}!${label}`;
    }
    return label;
  }

  private makeRangeLabel(
    anchor: CellCoord,
    end: CellCoord,
    refSheetId: string,
  ): string {
    const { editingSheetId, sheets } = this.state;
    const prefix =
      editingSheetId && refSheetId !== editingSheetId
        ? `${serializeSheetName(sheets[refSheetId].name)}!`
        : "";
    return `${prefix}${coordToLabel(anchor)}:${coordToLabel(end)}`;
  }

  // =======================================================================
  // PUBLIC API — Cell actions
  // =======================================================================

  setCellInput(row: number, col: number, input: string): void {
    this.withUndoHistory(() => {
      const { sheets, activeSheetId } = this.state;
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

      this.doRecalc();
      this.set({ sheets: { ...sheets }, ...this.dismissClipboardOverlayPatch() });
    });
    this.persistState();
  }

  clearSelectedCells(): void {
    this.withUndoHistory(() => {
      const { sheets, activeSheetId, selection } = this.state;
      const sheet = sheets[activeSheetId];
      for (const coord of iterateSelection(selection)) {
        const key = cellKey(coord.row, coord.col);
        if (sheet.cells[key]) {
          const cell = sheet.cells[key];
          sheet.cells[key] = {
            ...cell,
            input: "",
            value: null,
            formula: undefined,
          };
        }
      }
      this.doRecalc();
      this.set({ sheets: { ...sheets }, ...this.dismissClipboardOverlayPatch() });
    });
    this.persistState();
  }

  formatSelectedCells(format: Partial<CellFormat>): void {
    this.withUndoHistory(() => {
      const { sheets, activeSheetId, selection } = this.state;
      const sheet = sheets[activeSheetId];
      for (const coord of iterateSelection(selection)) {
        const key = cellKey(coord.row, coord.col);
        if (!sheet.cells[key]) {
          sheet.cells[key] = { input: "", value: null };
        }
        sheet.cells[key].format = { ...sheet.cells[key].format, ...format };
      }
      this.set({ sheets: { ...sheets }, ...this.dismissClipboardOverlayPatch() });
    });
    this.persistState();
  }

  // =======================================================================
  // PUBLIC API — Selection
  // =======================================================================

  setActiveCell(coord: CellCoord): void {
    this.set({
      selection: createSelection(coord),
      editingCell: null,
      ...this.dismissClipboardOverlayPatch(),
    });
  }

  setSelection(anchor: CellCoord, extent: CellCoord): void {
    this.set({
      selection: {
        activeCell: anchor,
        ranges: [{ start: anchor, end: extent }],
      },
      ...this.dismissClipboardOverlayPatch(),
    });
  }

  extendSelection(extent: CellCoord): void {
    const { selection } = this.state;
    const lastRange = selection.ranges[selection.ranges.length - 1];
    const newRange = { ...lastRange, end: extent };
    this.set({
      selection: {
        ...selection,
        ranges: [...selection.ranges.slice(0, -1), newRange],
      },
      ...this.dismissClipboardOverlayPatch(),
    });
  }

  // =======================================================================
  // PUBLIC API — Editing
  // =======================================================================

  startEditing(initialValue?: string): void {
    const { selection, sheets, activeSheetId } = this.state;
    const { activeCell } = selection;
    const sheet = sheets[activeSheetId];
    const cell = sheet.cells[cellKey(activeCell.row, activeCell.col)];
    const value = initialValue ?? cell?.input ?? "";
    this.set({
      editingCell: activeCell,
      editingSheetId: activeSheetId,
      editValue: value,
      editCursorPos: value.length,
      formulaRefAnchor: null,
      formulaRefCurrent: null,
      formulaRefSheetId: null,
      formulaRefInsertPos: 0,
      formulaRefLength: 0,
      showClipboardOverlay: false,
    });
  }

  setEditValue(value: string): void {
    this.set({ editValue: value });
  }

  setEditCursorPos(pos: number): void {
    this.set({ editCursorPos: pos });
  }

  commitEdit(): void {
    const { editingCell, editValue, editingSheetId, activeSheetId } =
      this.state;
    if (!editingCell) return;
    const targetSheet = editingSheetId ?? activeSheetId;
    if (targetSheet !== activeSheetId) {
      this.set({ activeSheetId: targetSheet });
    }
    this.setCellInput(editingCell.row, editingCell.col, editValue);
    this.set({
      editingCell: null,
      editingSheetId: null,
      editValue: "",
      selection: createSelection(editingCell),
      formulaRefAnchor: null,
      formulaRefCurrent: null,
      formulaRefSheetId: null,
    });
  }

  cancelEdit(): void {
    const { editingSheetId, activeSheetId } = this.state;
    const targetSheet = editingSheetId ?? activeSheetId;
    this.set({
      activeSheetId: targetSheet,
      editingCell: null,
      editingSheetId: null,
      editValue: "",
      formulaRefAnchor: null,
      formulaRefCurrent: null,
      formulaRefSheetId: null,
    });
  }

  // =======================================================================
  // PUBLIC API — Formula ref insertion
  // =======================================================================

  isFormulaMode(): boolean {
    const { editingCell, editValue } = this.state;
    return editingCell !== null && editValue.trimStart().startsWith("=");
  }

  isAtRefInsertPoint(): boolean {
    const { editValue, editCursorPos, formulaRefAnchor } = this.state;
    if (formulaRefAnchor) return true;
    if (editCursorPos !== editValue.length) return false;
    if (editValue.length === 0) return false;
    const lastChar = editValue[editValue.length - 1];
    return "=+-*/(&,><:".includes(lastChar);
  }

  insertFormulaRef(coord: CellCoord): void {
    const { editValue, editCursorPos, activeSheetId } = this.state;
    const label = this.makeRefLabel(coord, activeSheetId);
    const pos = editCursorPos;

    const before = editValue.slice(0, pos);
    const after = editValue.slice(pos);

    const partialMatch = before.match(/[\w$]*$/);
    const partialLen = partialMatch ? partialMatch[0].length : 0;

    const newBefore = before.slice(0, before.length - partialLen);
    const newValue = newBefore + label + after;
    const newCursorPos = newBefore.length + label.length;

    this.set({
      editValue: newValue,
      editCursorPos: newCursorPos,
      formulaRefAnchor: coord,
      formulaRefCurrent: coord,
      formulaRefSheetId: activeSheetId,
      formulaRefInsertPos: newBefore.length,
      formulaRefLength: label.length,
    });
  }

  extendFormulaRef(coord: CellCoord): void {
    const {
      formulaRefAnchor,
      formulaRefSheetId,
      formulaRefInsertPos,
      formulaRefLength,
      editValue,
      activeSheetId,
    } = this.state;
    if (!formulaRefAnchor) return;

    const refSheet = formulaRefSheetId ?? activeSheetId;
    const anchor = formulaRefAnchor;
    let refText: string;
    if (anchor.row === coord.row && anchor.col === coord.col) {
      refText = this.makeRefLabel(anchor, refSheet);
    } else {
      refText = this.makeRangeLabel(anchor, coord, refSheet);
    }

    const before = editValue.slice(0, formulaRefInsertPos);
    const after = editValue.slice(formulaRefInsertPos + formulaRefLength);
    const newValue = before + refText + after;

    this.set({
      editValue: newValue,
      editCursorPos: formulaRefInsertPos + refText.length,
      formulaRefCurrent: coord,
      formulaRefLength: refText.length,
    });
  }

  moveFormulaRef(dRow: number, dCol: number, extend: boolean): void {
    const {
      formulaRefCurrent,
      formulaRefAnchor,
      editingCell,
      config,
      activeSheetId,
    } = this.state;

    const from = formulaRefCurrent ?? editingCell!;
    const newRow = Math.max(0, Math.min(config.rows - 1, from.row + dRow));
    const newCol = Math.max(0, Math.min(config.cols - 1, from.col + dCol));
    const target = { row: newRow, col: newCol };

    if (!formulaRefAnchor) {
      this.insertFormulaRef(target);
    } else if (extend) {
      this.extendFormulaRef(target);
    } else {
      const { formulaRefInsertPos, formulaRefLength, editValue, formulaRefSheetId } =
        this.state;
      const refSheet = formulaRefSheetId ?? activeSheetId;
      const label = this.makeRefLabel(target, refSheet);
      const before = editValue.slice(0, formulaRefInsertPos);
      const after = editValue.slice(formulaRefInsertPos + formulaRefLength);
      const newValue = before + label + after;

      this.set({
        editValue: newValue,
        editCursorPos: formulaRefInsertPos + label.length,
        formulaRefAnchor: target,
        formulaRefCurrent: target,
        formulaRefLength: label.length,
      });
    }
  }

  finishFormulaRef(): void {
    this.set({
      formulaRefAnchor: null,
      formulaRefCurrent: null,
      formulaRefSheetId: null,
    });
  }

  // =======================================================================
  // PUBLIC API — Sheets
  // =======================================================================

  addSheet(): void {
    const id = this.nextSheetId();
    const { sheets, sheetOrder } = this.state;
    const name = `Sheet${sheetOrder.length + 1}`;
    const sheet = this.createSheet(id, name);
    this.set({
      sheets: { ...sheets, [id]: sheet },
      sheetOrder: [...sheetOrder, id],
      activeSheetId: id,
      selection: createSelection({ row: 0, col: 0 }),
      editingCell: null,
      ...this.dismissClipboardOverlayPatch(),
    });
    this.persistState();
  }

  removeSheet(sheetId: string): void {
    const { sheets, sheetOrder, activeSheetId } = this.state;
    if (sheetOrder.length <= 1) return;
    const newOrder = sheetOrder.filter((id) => id !== sheetId);
    const newSheets = { ...sheets };
    delete newSheets[sheetId];
    const newActive =
      activeSheetId === sheetId ? newOrder[0] : activeSheetId;

    recalculate(newSheets, newOrder);

    this.set({
      sheets: newSheets,
      sheetOrder: newOrder,
      activeSheetId: newActive,
      selection: createSelection({ row: 0, col: 0 }),
      editingCell: null,
      ...this.dismissClipboardOverlayPatch(),
    });
    this.persistState();
  }

  renameSheet(sheetId: string, name: string): void {
    const { sheets } = this.state;
    const sheet = sheets[sheetId];
    if (!sheet) return;

    const nextName = name.trim();
    if (!nextName || nextName === sheet.name) return;
    if (Object.values(sheets).some((other) => other.id !== sheetId && other.name === nextName)) {
      return;
    }

    const previousName = sheet.name;
    sheet.name = nextName;

    for (const worksheet of Object.values(sheets)) {
      for (const cell of Object.values(worksheet.cells)) {
        const nextInput = renameSheetRefsInFormula(
          cell.input,
          previousName,
          nextName,
        );
        if (nextInput !== cell.input) {
          cell.input = nextInput;
          parseInput(cell);
        }
      }
    }

    const nextEditValue = renameSheetRefsInFormula(
      this.state.editValue,
      previousName,
      nextName,
    );

    recalculate(sheets, this.state.sheetOrder);

    this.set({
      sheets: { ...sheets },
      editValue: nextEditValue,
      editCursorPos: Math.min(this.state.editCursorPos, nextEditValue.length),
      ...this.dismissClipboardOverlayPatch(),
    });
    this.persistState();
  }

  setActiveSheet(sheetId: string): void {
    if (this.isFormulaMode()) {
      this.set({ activeSheetId: sheetId });
    } else {
      this.set({
        activeSheetId: sheetId,
        selection: createSelection({ row: 0, col: 0 }),
        editingCell: null,
        editingSheetId: null,
        ...this.dismissClipboardOverlayPatch(),
      });
    }
  }

  // =======================================================================
  // PUBLIC API — Resize
  // =======================================================================

  setColumnWidth(col: number, width: number): void {
    const { sheets, activeSheetId } = this.state;
    const sheet = sheets[activeSheetId];
    sheet.columnWidths[col] = Math.max(30, width);
    this.set({ sheets: { ...sheets }, ...this.dismissClipboardOverlayPatch() });
    this.persistState();
  }

  setRowHeight(row: number, height: number): void {
    const { sheets, activeSheetId } = this.state;
    const sheet = sheets[activeSheetId];
    sheet.rowHeights[row] = Math.max(16, height);
    this.set({ sheets: { ...sheets }, ...this.dismissClipboardOverlayPatch() });
    this.persistState();
  }

  // =======================================================================
  // PUBLIC API — Clipboard
  // =======================================================================

  copy(): void {
    const { selection, sheets, activeSheetId } = this.state;
    const sheet = sheets[activeSheetId];
    const bounds = getSelectionBounds(selection);
    const cells: SpreadsheetClipboard["cells"] = {};
    for (const coord of iterateSelection(selection)) {
      const key = cellKey(coord.row, coord.col);
      const cell = sheet.cells[key];
      const relKey = cellKey(
        coord.row - bounds.topLeft.row,
        coord.col - bounds.topLeft.col,
      );
      cells[relKey] = cell
        ? {
            input: cell.input,
            format: cell.format ? { ...cell.format } : undefined,
          }
        : null;
    }
    this.set({
      clipboard: { cells, bounds, sourceSheetId: activeSheetId },
      clipboardMode: "copy",
      showClipboardOverlay: true,
    });
  }

  cut(): void {
    this.copy();
    this.set({ clipboardMode: "cut", showClipboardOverlay: true });
  }

  dismissClipboardOverlay(): void {
    if (!this.state.showClipboardOverlay) return;
    this.set({ showClipboardOverlay: false });
  }

  copySelectionAsTSV(): string {
    const { selection, sheets, activeSheetId } = this.state;
    const sheet = sheets[activeSheetId];
    const bounds = getSelectionBounds(selection);
    const rows: string[][] = [];

    for (let r = bounds.topLeft.row; r <= bounds.bottomRight.row; r++) {
      const row: string[] = [];
      for (let c = bounds.topLeft.col; c <= bounds.bottomRight.col; c++) {
        const cell = sheet.cells[cellKey(r, c)];
        row.push(cellValueToClipboardText(cell?.value ?? null));
      }
      rows.push(row);
    }

    return stringifyTSV(rows);
  }

  getClipboardPayload(): SpreadsheetClipboardPayload | null {
    const { clipboard, clipboardMode } = this.state;
    if (!clipboard || !clipboardMode) return null;
    return cloneClipboardPayload({ clipboard, clipboardMode });
  }

  pasteText(text: string): void {
    const rows = parseTSV(text);
    if (rows.length === 0) return;
    if (rows.length === 1 && rows[0].length === 1 && rows[0][0] === "") return;

    this.withUndoHistory(() => {
      const { selection, sheets, activeSheetId } = this.state;
      const sheet = sheets[activeSheetId];
      const { activeCell } = selection;

      for (let r = 0; r < rows.length; r++) {
        for (let c = 0; c < rows[r].length; c++) {
          const dstKey = cellKey(activeCell.row + r, activeCell.col + c);
          const input = rows[r][c];
          if (input === "") {
            delete sheet.cells[dstKey];
            continue;
          }

          const cell: CellData = {
            input,
            value: null,
          };
          parseInput(cell);
          sheet.cells[dstKey] = cell;
        }
      }

      this.doRecalc();
      this.set({ sheets: { ...sheets }, showClipboardOverlay: false });
    });
    this.persistState();
  }

  pasteClipboardPayload(payload: SpreadsheetClipboardPayload): void {
    this.applyClipboardPaste(cloneClipboardPayload(payload), true);
  }

  paste(): void {
    const payload = this.getClipboardPayload();
    if (!payload) return;
    this.applyClipboardPaste(payload, false);
  }

  private applyClipboardPaste(
    payload: SpreadsheetClipboardPayload,
    replaceClipboardState: boolean,
  ): void {
    const { clipboard, clipboardMode } = payload;

    this.withUndoHistory(() => {
      const { selection, sheets, activeSheetId } = this.state;
      const sheet = sheets[activeSheetId];
      const { activeCell } = selection;
      const { topLeft, bottomRight } = clipboard.bounds;
      const rows = bottomRight.row - topLeft.row + 1;
      const cols = bottomRight.col - topLeft.col + 1;
      const rowOffset = activeCell.row - topLeft.row;
      const colOffset = activeCell.col - topLeft.col;

      if (clipboardMode === "cut") {
        const sourceSheet = sheets[clipboard.sourceSheetId];
        if (sourceSheet) {
          for (const [srcKey] of Object.entries(clipboard.cells)) {
            const [relRow, relCol] = srcKey.split(",").map((part) => parseInt(part, 10));
            delete sourceSheet.cells[cellKey(topLeft.row + relRow, topLeft.col + relCol)];
          }
        }
      }

      for (let r = 0; r < rows; r++) {
        for (let c = 0; c < cols; c++) {
          const srcKey = cellKey(r, c);
          if (!(srcKey in clipboard.cells)) continue;

          const dstKey = cellKey(activeCell.row + r, activeCell.col + c);
          const srcCell = clipboard.cells[srcKey];

          if (srcCell === null) {
            delete sheet.cells[dstKey];
            continue;
          }

          const input =
            clipboardMode === "copy"
              ? translateFormulaReferences(srcCell.input, rowOffset, colOffset)
              : srcCell.input;
          const newCell: CellData = {
            input,
            value: null,
            format: srcCell.format ? { ...srcCell.format } : undefined,
          };
          parseInput(newCell);
          sheet.cells[dstKey] = newCell;
        }
      }

      this.doRecalc();
      this.set({
        sheets: { ...sheets },
        showClipboardOverlay: false,
        ...(replaceClipboardState || clipboardMode === "cut"
          ? {
              clipboard:
                clipboardMode === "cut" ? null : cloneClipboard(clipboard),
              clipboardMode: clipboardMode === "cut" ? null : "copy",
            }
          : {}),
      });
    });
    this.persistState();
  }

  // =======================================================================
  // PUBLIC API — History
  // =======================================================================

  undo(): void {
    undoFn(
      () => ({
        undoStack: this.state.undoStack,
        redoStack: this.state.redoStack,
      }),
      (h) => this.set(h),
      (sheets) => {
        for (const sheet of Object.values(sheets)) {
          for (const cell of Object.values(sheet.cells)) {
            parseInput(cell);
          }
        }
        recalculate(sheets, this.state.sheetOrder);
        this.set({ sheets, ...this.dismissClipboardOverlayPatch() });
      },
    );
    this.persistState();
  }

  redo(): void {
    redoFn(
      () => ({
        undoStack: this.state.undoStack,
        redoStack: this.state.redoStack,
      }),
      (h) => this.set(h),
      (sheets) => {
        for (const sheet of Object.values(sheets)) {
          for (const cell of Object.values(sheet.cells)) {
            parseInput(cell);
          }
        }
        recalculate(sheets, this.state.sheetOrder);
        this.set({ sheets, ...this.dismissClipboardOverlayPatch() });
      },
    );
    this.persistState();
  }

  // =======================================================================
  // PUBLIC API — Helpers
  // =======================================================================

  getActiveSheet(): Worksheet {
    const { sheets, activeSheetId } = this.state;
    return sheets[activeSheetId];
  }

  getCellData(
    sheetId: string,
    row: number,
    col: number,
  ): CellData | undefined {
    return this.state.sheets[sheetId]?.cells[cellKey(row, col)];
  }
}
