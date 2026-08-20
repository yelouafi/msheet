import type { CellCoord } from "@msheet/core/types";
import type {
  Direction,
  SpreadsheetFillSelectionCommand,
  SpreadsheetFormulaSuggestionFunction,
  SpreadsheetPivotTableGridFilterMenuTarget,
  SpreadsheetSession,
} from "@msheet/session";

export type KeyboardTarget = "grid" | "editor";
export type PointerMode =
  | "idle"
  | "selecting"
  | "formulaRef"
  | "fill"
  | "formatPainter";
export type EditorSurface = "cell" | "formulaBar";

export interface KeyInput {
  code?: string;
  key: string;
  shift?: boolean;
  meta?: boolean;
  ctrl?: boolean;
  alt?: boolean;
}

export type PivotTableFilterMenuIntent =
  | {
      kind: "openPivotTableFilterMenu";
      target: SpreadsheetPivotTableGridFilterMenuTarget;
    }
  | {
      kind: "closePivotTableFilterMenu";
    };

export interface InteractionState {
  keyboardTarget: KeyboardTarget;
  pointerMode: PointerMode;
}

export type InteractionListener = () => void;

function shouldInsertSoftLineBreak(input: KeyInput): boolean {
  return input.key === "Enter" && Boolean(input.alt || input.ctrl || input.meta);
}

function shouldPreserveClipboardOverlayForGridKey(input: KeyInput): boolean {
  const { key, shift = false, meta = false, ctrl = false, alt = false } = input;
  if (alt) return false;
  if (
    key === "ArrowUp"
    || key === "ArrowDown"
    || key === "ArrowLeft"
    || key === "ArrowRight"
  ) {
    return true;
  }
  if (key === "Tab") return true;
  if (key === "Enter" && shift && !meta && !ctrl) return true;
  return false;
}

/**
 * Headless controller that maps keyboard and pointer events onto a spreadsheet session.
 */
export class SpreadsheetInteractionController {
  private state: InteractionState = {
    keyboardTarget: "grid",
    pointerMode: "idle",
  };

  private listeners = new Set<InteractionListener>();

  /**
   * Creates a controller bound to a spreadsheet session.
   */
  constructor(private readonly session: SpreadsheetSession) {
    this.session.subscribe(() => this.syncWithSession());
    this.syncWithSession();
  }

  /**
   * Returns the current interaction state.
   */
  getState(): InteractionState {
    return this.state;
  }

  /**
   * Registers a listener that fires when interaction state changes.
   */
  subscribe(listener: InteractionListener): () => void {
    this.listeners.add(listener);
    return () => this.listeners.delete(listener);
  }

  private notify(): void {
    for (const listener of this.listeners) listener();
  }

  private set(partial: Partial<InteractionState>): void {
    const next = { ...this.state, ...partial };
    if (
      next.keyboardTarget === this.state.keyboardTarget &&
      next.pointerMode === this.state.pointerMode
    ) {
      return;
    }
    this.state = next;
    this.notify();
  }

  private syncWithSession(): void {
    const sessionState = this.session.getState();
    if (
      this.session.pivotTables.getActiveGridFilterMenuTarget()
      && !this.session.pivotTables.getActiveGridFilterMenuReadModel()
    ) {
      this.session.pivotTables.clearActiveGridFilterMenuTarget();
    }
    if (sessionState.editingCell && this.state.pointerMode === "formatPainter") {
      this.session.formatPainter.cancel();
      this.set({ pointerMode: "idle" });
      return;
    }
    if (!sessionState.editingCell) {
      const formatPainterActive = this.session.formatPainter.getReadModel().active;
      const nextPointerMode =
        this.state.pointerMode === "selecting"
          || this.state.pointerMode === "fill"
          || (this.state.pointerMode === "formatPainter" && formatPainterActive)
          ? this.state.pointerMode
          : "idle";
      this.set({
        keyboardTarget: "grid",
        pointerMode: nextPointerMode,
      });
    }
  }

  /**
   * Switches keyboard focus back to the grid surface.
   */
  focusGrid(): void {
    this.set({ keyboardTarget: "grid" });
  }

  /**
   * Switches keyboard focus to the editor and optionally updates its selection.
   */
  focusEditor(start?: number, end?: number): void {
    this.cancelFormatPainting();
    if (start !== undefined || end !== undefined) {
      this.session.editor.focusEditor(start, end);
    }
    this.set({ keyboardTarget: "editor" });
  }

  /**
   * Handles semantic PivotTable filter-menu intents from renderer-owned grid affordances.
   */
  handlePivotTableFilterMenuIntent(
    intent: PivotTableFilterMenuIntent,
  ): boolean {
    switch (intent.kind) {
      case "openPivotTableFilterMenu": {
        const opened = this.session.pivotTables.setActiveGridFilterMenuTarget(
          intent.target,
        );
        if (opened) this.focusGrid();
        return opened;
      }
      case "closePivotTableFilterMenu":
        this.session.pivotTables.clearActiveGridFilterMenuTarget();
        this.focusGrid();
        return true;
    }
  }

  /**
   * Handles a key press while the grid surface owns keyboard focus.
   */
  handleGridKey(input: KeyInput): boolean {
    const handled = this.handleGridKeyAction(input);
    if (handled && !shouldPreserveClipboardOverlayForGridKey(input)) {
      this.session.clipboard.dismissOverlay();
    }
    return handled;
  }

  private handleGridKeyAction(input: KeyInput): boolean {
    const {
      code,
      key,
      shift = false,
      meta = false,
      ctrl = false,
      alt = false,
    } = input;
    const state = this.session.getState();
    if (state.editingCell) return false;

    if (key === "Escape" && this.state.pointerMode === "formatPainter") {
      this.cancelFormatPainting();
      return true;
    }

    if (alt && !meta && !ctrl && (key === "=" || code === "Equal")) {
      return this.startFormulaSuggestion("sum");
    }

    if ((meta || ctrl) && key === "z") {
      this.session.toolbar.executeHistoryClipboardCommand({
        kind: shift ? "redo" : "undo",
      });
      return true;
    }
    if ((meta || ctrl) && !shift && key.toLowerCase() === "d") {
      this.fillSelection("down");
      return true;
    }
    if ((meta || ctrl) && !shift && key.toLowerCase() === "r") {
      this.fillSelection("right");
      return true;
    }
    if ((meta || ctrl) && key === "b") {
      this.session.toolbar.toggleFormat("bold");
      return true;
    }
    if ((meta || ctrl) && key === "i") {
      this.session.toolbar.toggleFormat("italic");
      return true;
    }
    if ((meta || ctrl) && key === "u") {
      this.session.toolbar.toggleFormat("underline");
      return true;
    }

    if (key === " ") {
      const checkbox = this.session.dataValidation.getCheckboxReadModel(
        state.activeSheetId,
        state.selection.activeCell,
      );
      if (!checkbox || checkbox.state === "invalid") return false;
      return this.toggleCheckbox(state.selection.activeCell);
    }

    switch (key) {
      case "ArrowUp":
        this.session.selection.navigate("up", shift);
        return true;
      case "ArrowDown":
        this.session.selection.navigate("down", shift);
        return true;
      case "ArrowLeft":
        this.session.selection.navigate("left", shift);
        return true;
      case "ArrowRight":
        this.session.selection.navigate("right", shift);
        return true;
      case "Tab":
        this.session.selection.tab(shift);
        return true;
      case "Enter":
        this.session.selection.enterFromGrid(shift);
        if (!shift) this.set({ keyboardTarget: "editor", pointerMode: "idle" });
        return true;
      case "Escape":
        this.focusGrid();
        return true;
      case "F2":
        this.session.editor.startEditing();
        this.set({ keyboardTarget: "editor", pointerMode: "idle" });
        return true;
      case "Delete":
      case "Backspace":
        this.session.toolbar.clearSelection();
        return true;
      default:
        if (key.length === 1 && !meta && !ctrl && !alt) {
          this.session.editor.startEditing(key);
          this.set({ keyboardTarget: "editor", pointerMode: "idle" });
          return true;
        }
        return false;
    }
  }

  /** Starts an editable, session-owned formula suggestion from any app entry point. */
  startFormulaSuggestion(functionKind: SpreadsheetFormulaSuggestionFunction): boolean {
    this.cancelFormatPainting();
    const handled = this.session.formulaSuggestions.execute({
      kind: "startFormulaSuggestion",
      function: functionKind,
    });
    if (handled) {
      this.set({ keyboardTarget: "editor", pointerMode: "idle" });
    }
    return handled;
  }

  /** Executes a session-owned source-edge fill from keyboard or app chrome. */
  fillSelection(direction: SpreadsheetFillSelectionCommand["direction"]): boolean {
    this.cancelFormatPainting();
    return this.session.fill.execute({ kind: "fillSelection", direction });
  }

  /** Captures the current selection's formatting and arms one-shot painting. */
  startFormatPainting(): boolean {
    if (!this.session.formatPainter.capture()) return false;
    this.set({ keyboardTarget: "grid", pointerMode: "formatPainter" });
    return true;
  }

  /** Cancels an armed Format Painter interaction. */
  cancelFormatPainting(): boolean {
    const cancelled = this.session.formatPainter.cancel();
    if (this.state.pointerMode === "formatPainter") {
      this.set({ keyboardTarget: "grid", pointerMode: "idle" });
      return true;
    }
    return cancelled;
  }

  /**
   * Handles a key press while a cell editor or formula bar owns keyboard focus.
   */
  handleEditorKey(input: KeyInput, surface: EditorSurface): boolean {
    const { key, shift = false, meta = false, ctrl = false, alt = false } = input;

    if (shouldInsertSoftLineBreak(input)) {
      this.session.editor.insertText("\n");
      this.set({ keyboardTarget: "editor", pointerMode: "idle" });
      return true;
    }

    if (meta || ctrl || alt) return false;

    const arrowDirection: Record<string, Direction> = {
      ArrowUp: "up",
      ArrowDown: "down",
      ArrowLeft: "left",
      ArrowRight: "right",
    };
    const direction = arrowDirection[key];
    if (
      direction
      && this.session.editor.isFormulaMode()
      && this.session.editor.isAtRefInsertPoint()
    ) {
      this.session.selection.navigate(direction, shift);
      this.set({ keyboardTarget: "editor", pointerMode: "formulaRef" });
      return true;
    }

    if (this.session.getState().formulaRefAnchor && key !== "Shift") {
      this.session.editor.finishFormulaRef();
      this.set({ pointerMode: "idle" });
    }

    if (key === "Enter") {
      let committed = false;
      if (surface === "cell") {
        committed = this.session.editor.commitEditAndMove(shift ? -1 : 1, 0);
      } else {
        committed = this.session.editor.commitEdit();
      }
      this.set({
        keyboardTarget: committed ? "grid" : "editor",
        pointerMode: "idle",
      });
      return true;
    }

    if (key === "Tab" && surface === "cell") {
      const committed = this.session.editor.commitEditAndMove(0, shift ? -1 : 1);
      this.set({
        keyboardTarget: committed ? "grid" : "editor",
        pointerMode: "idle",
      });
      return true;
    }

    if (key === "Escape") {
      this.session.editor.cancelEdit();
      this.set({ keyboardTarget: "grid", pointerMode: "idle" });
      return true;
    }

    return false;
  }

  /**
   * Starts selection, editing, or formula-reference interactions from a pointer down event.
   */
  pointerDownOnCell(
    coord: CellCoord,
    shift: boolean = false,
    additive: boolean = false,
  ): boolean {
    const sessionState = this.session.getState();

    if (this.state.pointerMode === "formatPainter") {
      this.session.selection.setActiveCell(coord);
      this.set({
        keyboardTarget: "grid",
        pointerMode: "formatPainter",
      });
      return true;
    }

    if (this.session.editor.isFormulaMode()) {
      this.session.editor.insertFormulaRef(coord);
      this.set({
        keyboardTarget: "editor",
        pointerMode: "formulaRef",
      });
      return true;
    }

    if (sessionState.editingCell) {
      if (!this.session.editor.commitEdit()) {
        this.set({ keyboardTarget: "editor", pointerMode: "idle" });
        return false;
      }
    }

    if (!shift && additive) {
      const hyperlink = this.session.grid.getStoredCellData(
        coord.row,
        coord.col,
        sessionState.activeSheetId,
      )?.hyperlink;
      if (hyperlink) {
        const result = this.session.hyperlinks.execute({
          kind: "activateHyperlink",
          sheetId: sessionState.activeSheetId,
          row: coord.row,
          col: coord.col,
        });
        this.set({ keyboardTarget: "grid", pointerMode: "idle" });
        return result.ok || result.code === "unsafeProtocol";
      }
    }

    if (shift) {
      this.session.selection.extend(coord);
    } else if (additive) {
      this.session.selection.addRange(coord);
    } else {
      this.session.selection.setActiveCell(coord);
    }

    if (!shift && !additive && this.toggleCheckbox(coord)) {
      this.set({
        keyboardTarget: "grid",
        pointerMode: "idle",
      });
      return true;
    }

    this.set({
      keyboardTarget: "grid",
      pointerMode: "selecting",
    });
    return true;
  }

  /** Handles a renderer-normalized checkbox toggle on a semantic cell target. */
  toggleCheckbox(coord: CellCoord): boolean {
    const checkbox = this.session.dataValidation.getCheckboxReadModel(
      this.session.getState().activeSheetId,
      coord,
    );
    if (!checkbox || checkbox.state === "invalid") return false;
    const result = this.session.dataValidation.toggleCheckbox(
      checkbox.sheetId,
      checkbox.coord,
    );
    return result.ok;
  }

  /**
   * Updates the active pointer interaction while dragging across cells.
   */
  pointerMoveToCell(coord: CellCoord): void {
    if (this.state.pointerMode === "formulaRef") {
      this.session.editor.extendFormulaRef(coord);
      return;
    }

    if (this.state.pointerMode === "selecting") {
      this.session.selection.extend(coord);
      return;
    }

    if (this.state.pointerMode === "formatPainter") {
      this.session.selection.extend(coord);
    }
  }

  /**
   * Finishes the current pointer interaction.
   */
  pointerUp(): void {
    if (this.state.pointerMode === "formatPainter") {
      const result = this.session.formatPainter.paint();
      this.set({ pointerMode: result.ok ? "idle" : "formatPainter" });
      return;
    }

    if (this.state.pointerMode === "formulaRef") {
      this.session.editor.finishFormulaRef();
    }

    if (this.state.pointerMode !== "fill") {
      this.set({ pointerMode: "idle" });
    }
  }
}
