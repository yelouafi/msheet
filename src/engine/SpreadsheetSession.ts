import type { CellCoord } from "./core/types";
import { SpreadsheetEngine, type SpreadsheetState } from "./SpreadsheetEngine";

export type Direction = "up" | "down" | "left" | "right";

export interface SessionState {
  editorSelectionStart: number;
  editorSelectionEnd: number;
}

export type SessionListener = () => void;

const DELTAS: Record<Direction, [number, number]> = {
  up: [-1, 0],
  down: [1, 0],
  left: [0, -1],
  right: [0, 1],
};

export class SpreadsheetSession {
  private state: SessionState = {
    editorSelectionStart: 0,
    editorSelectionEnd: 0,
  };

  private listeners = new Set<SessionListener>();

  constructor(private readonly engine: SpreadsheetEngine) {
    this.engine.subscribe(() => this.syncWithEngine());
    this.syncWithEngine();
  }

  getState(): SessionState {
    return this.state;
  }

  getEngineState(): SpreadsheetState {
    return this.engine.getState();
  }

  subscribe(listener: SessionListener): () => void {
    this.listeners.add(listener);
    return () => this.listeners.delete(listener);
  }

  subscribeToEngine(listener: () => void): () => void {
    return this.engine.subscribe(listener);
  }

  private notify(): void {
    for (const listener of this.listeners) listener();
  }

  private set(partial: Partial<SessionState>): void {
    const next = { ...this.state, ...partial };
    if (
      next.editorSelectionStart === this.state.editorSelectionStart &&
      next.editorSelectionEnd === this.state.editorSelectionEnd
    ) {
      return;
    }
    this.state = next;
    this.notify();
  }

  private clampSelection(start: number, end: number): { start: number; end: number } {
    const length = this.engine.getState().editValue.length;
    const min = Math.max(0, Math.min(start, end, length));
    const max = Math.max(0, Math.min(Math.max(start, end), length));
    return { start: min, end: max };
  }

  private setEditorSelectionState(start: number, end: number, syncCursor: boolean): void {
    const next = this.clampSelection(start, end);
    if (syncCursor && this.engine.getState().editingCell) {
      this.engine.setEditCursorPos(next.end);
    }
    this.set({
      editorSelectionStart: next.start,
      editorSelectionEnd: next.end,
    });
  }

  private syncWithEngine(): void {
    const engineState = this.engine.getState();
    if (!engineState.editingCell) {
      this.set({
        editorSelectionStart: 0,
        editorSelectionEnd: 0,
      });
      return;
    }

    const length = engineState.editValue.length;
    let { editorSelectionStart, editorSelectionEnd } = this.state;
    editorSelectionStart = Math.min(editorSelectionStart, length);
    editorSelectionEnd = Math.min(editorSelectionEnd, length);

    if (engineState.editCursorPos !== editorSelectionEnd) {
      editorSelectionStart = engineState.editCursorPos;
      editorSelectionEnd = engineState.editCursorPos;
    }

    this.set({ editorSelectionStart, editorSelectionEnd });
  }

  isFormulaMode(): boolean {
    return this.engine.isFormulaMode();
  }

  isAtRefInsertPoint(): boolean {
    return this.engine.isAtRefInsertPoint();
  }

  startEditing(initialValue?: string): void {
    this.engine.startEditing(initialValue);
    const { editCursorPos } = this.engine.getState();
    this.set({
      editorSelectionStart: editCursorPos,
      editorSelectionEnd: editCursorPos,
    });
  }

  focusEditor(start?: number, end?: number): void {
    const fallback = this.engine.getState().editCursorPos;
    this.setEditorSelectionState(start ?? fallback, end ?? start ?? fallback, true);
  }

  setEditorSelection(start: number, end: number = start): void {
    if (!this.engine.getState().editingCell) return;
    this.setEditorSelectionState(start, end, true);
  }

  setEditValue(value: string): void {
    const engineState = this.engine.getState();
    if (!engineState.editingCell) return;

    if (engineState.formulaRefAnchor) {
      this.engine.finishFormulaRef();
    }

    this.engine.setEditValue(value);
    const nextEnd = Math.min(this.state.editorSelectionEnd, value.length);
    const nextStart = Math.min(this.state.editorSelectionStart, nextEnd);
    this.setEditorSelectionState(nextStart, nextEnd, true);
  }

  insertText(text: string): void {
    const engineState = this.engine.getState();
    if (!engineState.editingCell) {
      this.startEditing(text);
      return;
    }

    if (engineState.formulaRefAnchor) {
      this.engine.finishFormulaRef();
    }

    const { start, end } = this.clampSelection(
      this.state.editorSelectionStart,
      this.state.editorSelectionEnd,
    );
    const nextValue =
      engineState.editValue.slice(0, start) +
      text +
      engineState.editValue.slice(end);
    const nextPos = start + text.length;

    this.engine.setEditValue(nextValue);
    this.setEditorSelectionState(nextPos, nextPos, true);
  }

  commitEdit(): void {
    this.engine.commitEdit();
    this.set({
      editorSelectionStart: 0,
      editorSelectionEnd: 0,
    });
  }

  commitEditAndMove(dRow: number, dCol: number): void {
    const state = this.engine.getState();
    if (!state.editingCell) return;
    if (state.formulaRefAnchor) {
      this.engine.finishFormulaRef();
    }
    this.commitEdit();
    this.moveActiveCellBy(dRow, dCol);
  }

  cancelEdit(): void {
    this.engine.cancelEdit();
    this.set({
      editorSelectionStart: 0,
      editorSelectionEnd: 0,
    });
  }

  dismissClipboardOverlay(): void {
    this.engine.dismissClipboardOverlay();
  }

  setActiveCell(coord: CellCoord): void {
    this.engine.setActiveCell(coord);
    this.set({
      editorSelectionStart: 0,
      editorSelectionEnd: 0,
    });
  }

  setSelection(anchor: CellCoord, extent: CellCoord): void {
    this.engine.setSelection(anchor, extent);
  }

  extendSelection(extent: CellCoord): void {
    this.engine.extendSelection(extent);
  }

  private moveActiveCellTo(coord: CellCoord): void {
    this.setActiveCell(coord);
  }

  private moveActiveCellBy(dRow: number, dCol: number): void {
    const { selection, config } = this.engine.getState();
    const { activeCell } = selection;
    const next = {
      row: Math.max(0, Math.min(config.rows - 1, activeCell.row + dRow)),
      col: Math.max(0, Math.min(config.cols - 1, activeCell.col + dCol)),
    };
    this.moveActiveCellTo(next);
  }

  navigate(direction: Direction, shift: boolean = false): void {
    const state = this.engine.getState();
    const [dRow, dCol] = DELTAS[direction];

    if (state.editingCell && this.engine.isFormulaMode() && this.engine.isAtRefInsertPoint()) {
      this.moveFormulaRef(dRow, dCol, shift);
      return;
    }

    if (state.editingCell) return;

    const { activeCell } = state.selection;
    const { rows, cols } = state.config;
    if (shift) {
      const lastRange = state.selection.ranges[state.selection.ranges.length - 1];
      const nr = Math.max(0, Math.min(rows - 1, lastRange.end.row + dRow));
      const nc = Math.max(0, Math.min(cols - 1, lastRange.end.col + dCol));
      this.engine.extendSelection({ row: nr, col: nc });
    } else {
      const nr = Math.max(0, Math.min(rows - 1, activeCell.row + dRow));
      const nc = Math.max(0, Math.min(cols - 1, activeCell.col + dCol));
      this.engine.setActiveCell({ row: nr, col: nc });
    }
  }

  tab(shift: boolean = false): void {
    const { selection, config } = this.engine.getState();
    const { activeCell } = selection;
    this.moveActiveCellTo({
      row: activeCell.row,
      col: shift
        ? Math.max(0, activeCell.col - 1)
        : Math.min(config.cols - 1, activeCell.col + 1),
    });
  }

  enterFromGrid(shift: boolean = false): void {
    if (shift) {
      this.moveActiveCellBy(-1, 0);
    } else if (!this.engine.getState().editingCell) {
      this.startEditing();
    }
  }

  editCell(): void {
    this.startEditing();
  }

  clearSelection(): void {
    if (!this.engine.getState().editingCell) {
      this.engine.clearSelectedCells();
    }
  }

  doubleClickCell(coord: CellCoord): void {
    this.moveActiveCellTo(coord);
    this.startEditing();
  }

  toggleFormat(kind: "bold" | "italic"): void {
    const s = this.engine.getState();
    const cell = this.engine.getCellData(
      s.activeSheetId,
      s.selection.activeCell.row,
      s.selection.activeCell.col,
    );
    if (kind === "bold") {
      this.engine.formatSelectedCells({ bold: !cell?.format?.bold });
    } else {
      this.engine.formatSelectedCells({ italic: !cell?.format?.italic });
    }
  }

  undo(): void {
    this.engine.undo();
  }

  redo(): void {
    this.engine.redo();
  }

  insertFormulaRef(coord: CellCoord): void {
    this.engine.insertFormulaRef(coord);
    const { editCursorPos } = this.engine.getState();
    this.setEditorSelectionState(editCursorPos, editCursorPos, false);
  }

  extendFormulaRef(coord: CellCoord): void {
    this.engine.extendFormulaRef(coord);
    const { editCursorPos } = this.engine.getState();
    this.setEditorSelectionState(editCursorPos, editCursorPos, false);
  }

  moveFormulaRef(dRow: number, dCol: number, extend: boolean): void {
    this.engine.moveFormulaRef(dRow, dCol, extend);
    const { editCursorPos } = this.engine.getState();
    this.setEditorSelectionState(editCursorPos, editCursorPos, false);
  }

  finishFormulaRef(): void {
    this.engine.finishFormulaRef();
    const { editCursorPos } = this.engine.getState();
    this.setEditorSelectionState(editCursorPos, editCursorPos, false);
  }
}
