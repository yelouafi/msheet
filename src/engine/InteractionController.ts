import type { CellCoord } from "./core/types";
import type { Direction } from "./SpreadsheetSession";
import { SpreadsheetSession } from "./SpreadsheetSession";

export type KeyboardTarget = "grid" | "editor";
export type PointerMode = "idle" | "selecting" | "formulaRef" | "fill";
export type EditorSurface = "cell" | "formulaBar";

export interface KeyInput {
  key: string;
  shift?: boolean;
  meta?: boolean;
  ctrl?: boolean;
  alt?: boolean;
}

export interface InteractionState {
  keyboardTarget: KeyboardTarget;
  pointerMode: PointerMode;
}

export type InteractionListener = () => void;

export class SpreadsheetInteractionController {
  private state: InteractionState = {
    keyboardTarget: "grid",
    pointerMode: "idle",
  };

  private listeners = new Set<InteractionListener>();

  constructor(private readonly session: SpreadsheetSession) {
    this.session.subscribeToEngine(() => this.syncWithSession());
    this.syncWithSession();
  }

  getState(): InteractionState {
    return this.state;
  }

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
    const engineState = this.session.getEngineState();
    if (!engineState.editingCell) {
      this.set({
        keyboardTarget: "grid",
        pointerMode: this.state.pointerMode === "fill" ? "fill" : "idle",
      });
    }
  }

  focusGrid(): void {
    this.set({ keyboardTarget: "grid" });
  }

  focusEditor(start?: number, end?: number): void {
    if (start !== undefined || end !== undefined) {
      this.session.focusEditor(start, end);
    }
    this.set({ keyboardTarget: "editor" });
  }

  handleGridKey(input: KeyInput): boolean {
    const { key, shift = false, meta = false, ctrl = false, alt = false } = input;
    const state = this.session.getEngineState();
    if (state.editingCell) return false;

    if ((meta || ctrl) && key === "z") {
      if (shift) this.session.redo();
      else this.session.undo();
      return true;
    }
    if ((meta || ctrl) && key === "b") {
      this.session.toggleFormat("bold");
      return true;
    }
    if ((meta || ctrl) && key === "i") {
      this.session.toggleFormat("italic");
      return true;
    }

    switch (key) {
      case "ArrowUp":
        this.session.navigate("up", shift);
        return true;
      case "ArrowDown":
        this.session.navigate("down", shift);
        return true;
      case "ArrowLeft":
        this.session.navigate("left", shift);
        return true;
      case "ArrowRight":
        this.session.navigate("right", shift);
        return true;
      case "Tab":
        this.session.tab(shift);
        return true;
      case "Enter":
        this.session.enterFromGrid(shift);
        if (!shift) this.set({ keyboardTarget: "editor", pointerMode: "idle" });
        return true;
      case "Escape":
        this.session.dismissClipboardOverlay();
        this.focusGrid();
        return true;
      case "F2":
        this.session.editCell();
        this.set({ keyboardTarget: "editor", pointerMode: "idle" });
        return true;
      case "Delete":
      case "Backspace":
        this.session.clearSelection();
        return true;
      default:
        if (key.length === 1 && !meta && !ctrl && !alt) {
          this.session.startEditing(key);
          this.set({ keyboardTarget: "editor", pointerMode: "idle" });
          return true;
        }
        return false;
    }
  }

  handleEditorKey(input: KeyInput, surface: EditorSurface): boolean {
    const { key, shift = false, meta = false, ctrl = false, alt = false } = input;
    if (meta || ctrl || alt) return false;

    const arrowDirection: Record<string, Direction> = {
      ArrowUp: "up",
      ArrowDown: "down",
      ArrowLeft: "left",
      ArrowRight: "right",
    };
    const direction = arrowDirection[key];
    if (direction && this.session.isFormulaMode() && this.session.isAtRefInsertPoint()) {
      this.session.navigate(direction, shift);
      this.set({ keyboardTarget: "editor", pointerMode: "formulaRef" });
      return true;
    }

    if (this.session.getEngineState().formulaRefAnchor && key !== "Shift") {
      this.session.finishFormulaRef();
      this.set({ pointerMode: "idle" });
    }

    if (key === "Enter") {
      if (surface === "cell") {
        this.session.commitEditAndMove(shift ? -1 : 1, 0);
      } else {
        this.session.commitEdit();
      }
      this.set({ keyboardTarget: "grid", pointerMode: "idle" });
      return true;
    }

    if (key === "Tab" && surface === "cell") {
      this.session.commitEditAndMove(0, shift ? -1 : 1);
      this.set({ keyboardTarget: "grid", pointerMode: "idle" });
      return true;
    }

    if (key === "Escape") {
      this.session.cancelEdit();
      this.set({ keyboardTarget: "grid", pointerMode: "idle" });
      return true;
    }

    return false;
  }

  pointerDownOnCell(coord: CellCoord, shift: boolean = false): void {
    const engineState = this.session.getEngineState();

    if (this.session.isFormulaMode()) {
      this.session.insertFormulaRef(coord);
      this.set({
        keyboardTarget: "editor",
        pointerMode: "formulaRef",
      });
      return;
    }

    if (engineState.editingCell) {
      this.session.commitEdit();
    }

    if (shift) {
      this.session.extendSelection(coord);
    } else {
      this.session.setActiveCell(coord);
    }

    this.set({
      keyboardTarget: "grid",
      pointerMode: "selecting",
    });
  }

  pointerMoveToCell(coord: CellCoord): void {
    if (this.state.pointerMode === "formulaRef") {
      this.session.extendFormulaRef(coord);
      return;
    }

    if (this.state.pointerMode === "selecting") {
      this.session.extendSelection(coord);
    }
  }

  pointerUp(): void {
    if (this.state.pointerMode === "formulaRef") {
      this.session.finishFormulaRef();
    }

    if (this.state.pointerMode !== "fill") {
      this.set({ pointerMode: "idle" });
    }
  }
}
