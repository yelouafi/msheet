import {areBoundsEqual, normalizeBounds} from "@msheet/core/bounds";
import type { Immutable } from "@msheet/core/owned-data";
import type { CellRange, SelectionState } from "@msheet/core/types";
import type { WorkbookSession, WorkbookNavigationDirection, WorkbookClipboardReadModel } from "@msheet/session/runtime";
import { getWorkbookHyperlinkDestination, getWorkbookClipboardTextReadModel, getWorkbookCheckboxReadModel, getWorkbookToolbarFilterReadModel } from "@msheet/session/runtime";
import type { KeyboardTarget, KeyInput, EditorSurface } from "./input-types";
import { findShortcut, WORKBOOK_GRID_SHORTCUTS, WORKBOOK_GRID_SELECTION_SHORTCUTS } from "./keyboard-shortcuts";
import { resolveReferencePickKey } from "./reference-pick-keys";

export type WorkbookInteractionIntent =
  | {readonly kind: "selectTable"; readonly sheetId: string; readonly data: Immutable<CellRange>; readonly full: Immutable<CellRange>; readonly add?: boolean; readonly detail?: number}
  | {readonly kind: "clearClipboard"}
  | { readonly kind: "pasteText"; readonly text: string }
  | { readonly kind: "selectAll" }
  | { readonly kind: "selectEntire"; readonly axis: "rows" | "columns" }
  | { readonly kind: "navigate"; readonly direction: WorkbookNavigationDirection; readonly extend?: boolean }
  | { readonly kind: "tab"; readonly backwards?: boolean }
  | { readonly kind: "keyboardTarget"; readonly target: KeyboardTarget }
  | { readonly kind: "select"; readonly sheetId: string; readonly selection: Immutable<SelectionState> }
  | { readonly kind: "selectHeader"; readonly sheetId: string; readonly header: Parameters<WorkbookSession["selectHeader"]>[1]; readonly extend?: boolean; readonly add?: boolean }
  | { readonly kind: "selectCell"; readonly sheetId: string; readonly cell: {readonly row: number; readonly col: number}; readonly extend?: boolean; readonly add?: boolean }
  | { readonly kind: "beginEdit"; readonly input?: string }
  | { readonly kind: "editInput"; readonly input: string; readonly selectionStart?: number; readonly selectionEnd?: number }
  | { readonly kind: "editSelection"; readonly start: number; readonly end: number }
  | { readonly kind: "insertEditText"; readonly text: string }
  | { readonly kind: "formulaAssistHover"; readonly menu: "autocomplete" | "signature"; readonly index: number }
  | { readonly kind: "formulaCompletion"; readonly key: string }
  | { readonly kind: "formulaSignatureOption"; readonly value: string }
  | { readonly kind: "commitEdit" }
  | { readonly kind: "commitEditAndNavigate"; readonly direction: WorkbookNavigationDirection }
  | { readonly kind: "commitEditAndTab"; readonly backwards?: boolean }
  | { readonly kind: "cancelEdit" }
  | { readonly kind: "undo" }
  | { readonly kind: "redo" };

export interface WorkbookInteractionState {
  readonly keyboardTarget: KeyboardTarget;
  readonly formulaReferencePointerId: number | null;
  readonly cellSelectionPointerId: number | null;
}
export type WorkbookInteractionResult = Awaited<ReturnType<WorkbookSession["commitEdit"]>>;
type HeaderSelection = Parameters<WorkbookSession["selectHeader"]>[1];

/** Input coordination for the immutable workbook session. The host reports
 * focus; command outcomes remain available for host error presentation. */
export class WorkbookInteractionController {
  private state: WorkbookInteractionState = Object.freeze({ keyboardTarget: "grid", formulaReferencePointerId: null, cellSelectionPointerId: null });
  private cellPointer: {
    id: number; sheetId: string; ready: boolean; released: boolean; settling: boolean;
    axis: "row" | "column" | null;
    snapshot: ReturnType<WorkbookSession["snapshot"]>;
    latest: {row: number; col: number} | null;
    painting: WorkbookClipboardReadModel | null;
    settled: Promise<void>; settle: () => void;
  } | null = null;
  private updatingCellPointer = false;
  private cellPointerPublications = 0;
  private pointerReference: NonNullable<ReturnType<WorkbookSession["snapshot"]>["editing"]>["reference"] = null;
  private updatingPointer = false;
  private pointerPublications = 0;
  private readonly listeners = new Set<() => void>();
  private epoch = 0;
  private disposed = false;
  private readonly unsubscribe: () => void;

  constructor(
    private readonly session: WorkbookSession,
    private readonly onListenerError: (error: unknown) => void,
  ) {
    this.state = Object.freeze({ keyboardTarget: session.snapshot().editing ? "editor" : "grid", formulaReferencePointerId: null, cellSelectionPointerId: null });
    let previous = session.snapshot();
    this.unsubscribe = session.subscribe(() => {
      const snapshot = session.snapshot(), pointer = this.cellPointer;
      const selectionChanged = snapshot.selection !== previous.selection || snapshot.workbook !== previous.workbook
        || snapshot.editing !== previous.editing || snapshot.activeSheetId !== previous.activeSheetId || snapshot.formatPainter !== previous.formatPainter;
      previous = snapshot;
      // Reference overlays may publish synchronously in response to selection.
      // Only changes that can redirect the drag count as competing publications.
      if (this.updatingCellPointer && selectionChanged) this.cellPointerPublications++;
      else if (!this.updatingCellPointer && pointer) {
        if (!pointer.ready && !snapshot.editing && snapshot.activeSheetId === pointer.sheetId) {
          pointer.ready = true; pointer.snapshot = snapshot;
        } else if (snapshot.selection !== pointer.snapshot.selection || snapshot.workbook !== pointer.snapshot.workbook
          || snapshot.editing !== pointer.snapshot.editing || snapshot.activeSheetId !== pointer.sheetId || snapshot.formatPainter !== pointer.painting) this.clearCellSelectionPointer();
      }
      if (this.updatingPointer) this.pointerPublications++;
      if (!this.updatingPointer && this.pointerReference !== session.snapshot().editing?.reference) this.clearFormulaReferencePointer();
      if (!session.snapshot().editing && this.state.keyboardTarget === "editor") {
        this.setKeyboardTarget("grid");
      }
    });
  }

  getState(): WorkbookInteractionState { return this.state; }

  getSelectionPointer(pointerId: number, includePending = false): {sheetId: string; axis: "row" | "column" | "both"} | null {
    if (this.disposed) return null;
    if (this.state.formulaReferencePointerId === pointerId && this.pointerReference?.sheetId)
      return {sheetId: this.pointerReference.sheetId, axis: this.pointerReference.axis === "all" ? "both" : this.pointerReference.axis ?? "both"};
    const pointer = this.cellPointer;
    return pointer?.id === pointerId && (pointer.ready || includePending) && !pointer.released
      ? {sheetId: pointer.sheetId, axis: pointer.axis ?? "both"} : null;
  }

  /** Resolve the gesture synchronously so the host can open a URL within user activation. */
  handleHyperlinkPointer(sheetId: string, cell: {readonly row: number; readonly col: number}, modified: boolean, extend = false) {
    this.assertLive();
    const snapshot = this.session.snapshot();
    if (!modified || extend || snapshot.editing || snapshot.formatPainter || snapshot.activeSheetId !== sheetId) return null;
    const destination = getWorkbookHyperlinkDestination(snapshot, {sheetId, cell});
    if (!destination.ok && destination.code !== "unsafeProtocol") return null;
    this.cancelPointers(); this.setKeyboardTarget("grid");
    if (destination.ok && destination.kind === "internal") this.session.select(destination.sheetId, destination.selection);
    return destination;
  }

  async beginCellPointer(pointerId: number, sheetId: string, cell: {readonly row: number; readonly col: number}, extend = false, add = false): Promise<WorkbookInteractionResult> {
    return this.beginSelectionPointer(pointerId, sheetId, cell, extend, null, add);
  }

  async beginHeaderPointer(pointerId: number, sheetId: string, header: HeaderSelection, extend = false, add = false): Promise<WorkbookInteractionResult> {
    this.assertLive();
    if (this.updatingPointer || this.updatingCellPointer || !Number.isSafeInteger(pointerId) || pointerId < 0) return null;
    if (header.kind === "all") return this.dispatch({kind: "selectHeader", sheetId, header});
    const cell = {row: header.kind === "row" ? header.index : 0, col: header.kind === "column" ? header.index : 0};
    if (!this.updatingPointer && this.session.canPickFormulaReference()) {
      this.clearCellSelectionPointer(); this.clearFormulaReferencePointer();
      this.updateFormulaReferencePointer(pointerId, sheetId, cell, extend, header.kind); return null;
    }
    return this.beginSelectionPointer(pointerId, sheetId, cell, extend, header.kind, add);
  }

  async moveHeaderPointer(pointerId: number, sheetId: string, header: HeaderSelection): Promise<WorkbookInteractionResult> {
    this.assertLive();
    if (header.kind !== "all" && this.state.formulaReferencePointerId === pointerId && this.pointerReference?.axis === header.kind) {
      this.moveFormulaReferencePointer(pointerId, sheetId, {row: header.kind === "row" ? header.index : 0,
        col: header.kind === "column" ? header.index : 0}); return null;
    }
    if (header.kind === "all" || this.cellPointer?.axis !== header.kind) return null;
    return this.moveCellPointer(pointerId, sheetId, {row: header.kind === "row" ? header.index : 0,
      col: header.kind === "column" ? header.index : 0});
  }

  private async beginSelectionPointer(pointerId: number, sheetId: string, cell: {readonly row: number; readonly col: number}, extend: boolean, axis: "row" | "column" | null, add = false): Promise<WorkbookInteractionResult> {
    this.assertLive();
    if (this.updatingCellPointer || !Number.isSafeInteger(pointerId) || pointerId < 0) return null;
    if (!axis && this.beginFormulaReferencePointer(pointerId, sheetId, cell, extend)) return null;
    const epoch = ++this.epoch;
    const painting = this.session.snapshot().formatPainter;
    if (painting) {extend = false; add = false;}
    this.clearCellSelectionPointer(); this.clearFormulaReferencePointer();
    this.updatingCellPointer = true; this.cellPointerPublications = 0;
    let operation: Promise<WorkbookInteractionResult>;
    try {operation = axis ? this.session.selectHeader(sheetId, {kind: axis, index: axis === "row" ? cell.row : cell.col}, extend, add)
      : this.session.selectCell(sheetId, cell, extend, add);}
    finally {this.updatingCellPointer = false;}
    const snapshot = this.session.snapshot();
    let settle!: () => void;
    const settled = new Promise<void>(resolve => {settle = resolve;});
    const pointer = {painting, settled, settle, id: pointerId, sheetId, axis, ready: !snapshot.editing, released: false, settling: true, snapshot, latest: null as {row: number; col: number} | null};
    if (this.epoch === epoch && this.cellPointerPublications <= 1 && snapshot.activeSheetId === sheetId) {
      this.cellPointer = pointer;
      this.setState({...this.state, cellSelectionPointerId: pointerId});
    }
    try {
      const outcome = await this.finishEdit(operation, epoch);
      if (this.cellPointer !== pointer) return outcome;
      const current = this.session.snapshot();
      if (!pointer.ready || current.editing || outcome?.status === "rejected"
        || outcome?.status === "committed" && current.workbook !== outcome.commit.after
        || outcome?.status === "unchanged" && current.workbook !== outcome.snapshot) {
        this.clearCellSelectionPointer(); return outcome;
      }
      if (pointer.latest) {
        const released = pointer.released; pointer.released = false;
        const movement = this.moveCellPointer(pointer.id, pointer.sheetId, pointer.latest);
        pointer.released = released; await movement;
      }
      pointer.settling = false;
      if (pointer.released && !pointer.painting && this.cellPointer === pointer) this.clearCellSelectionPointer();
      return outcome;
    } catch (error) {
      if (this.cellPointer === pointer) this.clearCellSelectionPointer();
      throw error;
    } finally {pointer.settle();}
  }

  async moveCellPointer(pointerId: number, sheetId: string, cell: {readonly row: number; readonly col: number}): Promise<WorkbookInteractionResult> {
    this.assertLive();
    if (this.state.formulaReferencePointerId === pointerId) {
      this.moveFormulaReferencePointer(pointerId, sheetId, cell); return null;
    }
    const pointer = this.cellPointer;
    if (!pointer || pointer.released || pointer.id !== pointerId || pointer.sheetId !== sheetId || this.updatingCellPointer) return null;
    if (!Number.isSafeInteger(cell.row) || !Number.isSafeInteger(cell.col)) return null;
    const sheet = this.session.snapshot().workbook.sheet(sheetId);
    if (cell.row < 0 || cell.col < 0 || cell.row >= sheet.rows || cell.col >= sheet.columns) return null;
    if (!pointer.ready) {if (!pointer.released) pointer.latest = {...cell}; return null;}
    const epoch = this.epoch;
    this.updatingCellPointer = true; this.cellPointerPublications = 0;
    let operation: Promise<WorkbookInteractionResult>;
    try {operation = pointer.axis ? this.session.selectHeader(sheetId, {kind: pointer.axis, index: pointer.axis === "row" ? cell.row : cell.col}, true)
      : this.session.selectCell(sheetId, cell, true);}
    finally {this.updatingCellPointer = false;}
    const snapshot = this.session.snapshot();
    if (this.cellPointer === pointer) {
      if (this.epoch !== epoch || this.cellPointerPublications > 1 || snapshot.editing
        || snapshot.workbook !== pointer.snapshot.workbook || snapshot.activeSheetId !== sheetId) this.clearCellSelectionPointer();
      else {pointer.snapshot = snapshot; pointer.latest = null;}
    }
    return operation;
  }

  /** Releases selection and applies an armed painter only after selection has settled. */
  async finishCellPointer(pointerId: number): Promise<WorkbookInteractionResult> {
    this.assertLive();
    const pointer = this.cellPointer;
    if (!pointer?.painting || pointer.id !== pointerId) {this.endCellPointer(pointerId); return null;}
    if (pointer.released) return null;
    pointer.released = true;
    this.setState({...this.state, cellSelectionPointerId: null});
    await pointer.settled;
    if (this.disposed || this.cellPointer !== pointer || this.session.snapshot().formatPainter !== pointer.painting) return null;
    this.clearCellSelectionPointer();
    return this.session.paintFormats();
  }

  startFormatPainting(): WorkbookInteractionResult {
    this.assertLive(); this.epoch++;
    this.clearCellSelectionPointer(); this.clearFormulaReferencePointer();
    const result = this.session.captureFormatPainter();
    if (result.status === "rejected") return result;
    this.setKeyboardTarget("grid"); return null;
  }

  cancelFormatPainting(): boolean {
    this.assertLive(); this.epoch++; this.clearCellSelectionPointer();
    return this.session.cancelFormatPainter();
  }

  endCellPointer(pointerId: number, cancelled = false): boolean {
    this.assertLive();
    if (this.state.formulaReferencePointerId === pointerId) return this.endFormulaReferencePointer(pointerId);
    const pointer = this.cellPointer;
    if (!pointer || pointer.id !== pointerId || pointer.released) return false;
    // Publication may make the selection ready before begin has replayed its
    // buffered movement. Release must retain that destination until replay.
    if (cancelled || pointer.ready && !pointer.settling) this.clearCellSelectionPointer();
    else {pointer.released = true; this.setState({...this.state, cellSelectionPointerId: null});}
    return true;
  }

  /** Host teardown may run after controller disposal. Pending drags must not resume. */
  cancelPointers(): void {
    if (this.disposed) return;
    this.epoch++;
    this.clearCellSelectionPointer(); this.clearFormulaReferencePointer();
  }

  private clearCellSelectionPointer(): void {
    this.cellPointer = null;
    if (this.state.cellSelectionPointerId !== null) this.setState({...this.state, cellSelectionPointerId: null});
  }

  beginFormulaReferencePointer(pointerId: number, sheetId: string, cell: {readonly row: number; readonly col: number}, extend = false): boolean {
    this.assertLive();
    if (this.updatingPointer || !Number.isSafeInteger(pointerId) || pointerId < 0 || !this.session.canPickFormulaReference()) return false;
    this.clearCellSelectionPointer();
    this.clearFormulaReferencePointer();
    return this.updateFormulaReferencePointer(pointerId, sheetId, cell, extend);
  }

  moveFormulaReferencePointer(pointerId: number, sheetId: string, cell: {readonly row: number; readonly col: number}): boolean {
    this.assertLive();
    if (this.updatingPointer || this.state.formulaReferencePointerId !== pointerId || !this.pointerReference) return false;
    // A drag stays on its initial worksheet; switching tabs starts a new pick.
    if (this.pointerReference.sheetId !== sheetId) return false;
    return this.updateFormulaReferencePointer(pointerId, sheetId, cell, true, this.pointerReference.axis);
  }

  endFormulaReferencePointer(pointerId: number): boolean {
    this.assertLive();
    if (this.state.formulaReferencePointerId === null || this.state.formulaReferencePointerId !== pointerId) return false;
    this.epoch++;
    this.clearFormulaReferencePointer();
    return true;
  }

  private updateFormulaReferencePointer(pointerId: number, sheetId: string, cell: {readonly row: number; readonly col: number}, extend: boolean, axis?: Parameters<WorkbookSession["pickFormulaReference"]>[3]): boolean {
    const epoch = ++this.epoch;
    this.pointerPublications = 0;
    this.updatingPointer = true;
    let handled: boolean;
    try { handled = this.session.pickFormulaReference(sheetId, cell, extend, axis); }
    finally { this.updatingPointer = false; }
    const edit = this.session.snapshot().editing;
    if (!handled) return false;
    if (this.epoch !== epoch || this.pointerPublications !== 1 || edit?.status !== "editing" || !edit.reference) {
      this.clearFormulaReferencePointer();
      return true;
    }
    this.pointerReference = edit.reference;
    this.setState({...this.state, keyboardTarget: "editor", formulaReferencePointerId: pointerId});
    return true;
  }

  private clearFormulaReferencePointer(): void {
    this.pointerReference = null;
    if (this.state.formulaReferencePointerId !== null) this.setState({...this.state, formulaReferencePointerId: null});
  }

  handleFormulaReferencePick(sheetId: string, cell: {readonly row: number; readonly col: number}, extend = false): boolean {
    this.assertLive();
    const epoch = ++this.epoch;
    const handled = this.session.pickFormulaReference(sheetId, cell, extend);
    if (handled && this.epoch === epoch) this.setKeyboardTarget("editor");
    return handled;
  }

  /** Null leaves the key with the host; a promise means prevent the default
   * immediately, then observe the asynchronous command outcome. */
  handleGridKey(input: KeyInput): Promise<WorkbookInteractionResult> | null {
    this.assertLive();
    if (this.session.snapshot().editing || input.alt || input.composing) return null;
    // An active pick owns Enter and Escape (`resolveReferencePickKey`): no edit begins and the clipboard stays.
    if (resolveReferencePickKey(this.session.snapshot(), input)) return null;
    if (input.meta || input.ctrl) {
      const command = findShortcut(WORKBOOK_GRID_SHORTCUTS, input)?.commandId;
      if (command === "undo" || command === "redo") return this.dispatch({kind: command});
      if (this.state.keyboardTarget !== "grid") return null;
      const selectionCommand = findShortcut(WORKBOOK_GRID_SELECTION_SHORTCUTS, input)?.commandId;
      if (selectionCommand === "select-all") return this.dispatch({kind: "selectAll"});
      if (selectionCommand === "select-entire-column") return this.dispatch({kind: "selectEntire", axis: "columns"});
      const style = command === "format-bold" ? "bold" : command === "format-italic" ? "italic" : command === "format-underline" ? "underline" : null;
      if (style) return this.session.execute({kind: "session.toggleTextStyle", style});
      if (command === "fill-down" || command === "fill-right")
        return this.session.fillSelection({kind: "copy", direction: command === "fill-down" ? "down" : "right"});
      if (command === "create-filter") {
        // The same toggle as the filter menu items and toolbar button: create, or clear the sheet's filters.
        const filter = getWorkbookToolbarFilterReadModel(this.session.snapshot()).primary;
        return filter.enabled && filter.command ? this.session.execute(filter.command) : null;
      }
      return null;
    }
    const directions: Record<string, WorkbookNavigationDirection> = {
      ArrowUp: "up", ArrowDown: "down", ArrowLeft: "left", ArrowRight: "right",
    };
    const direction = Object.hasOwn(directions, input.key) ? directions[input.key] : undefined;
    if (direction) return this.dispatch({ kind: "navigate", direction, extend: input.shift });
    if (this.state.keyboardTarget === "grid" && findShortcut(WORKBOOK_GRID_SELECTION_SHORTCUTS, input)?.commandId === "select-entire-row")
      return this.dispatch({kind: "selectEntire", axis: "rows"});
    if (input.key === " " && !input.shift && this.state.keyboardTarget === "grid") {
      const snapshot = this.session.snapshot();
      const checkbox = getWorkbookCheckboxReadModel(snapshot.workbook, snapshot.activeSheetId, snapshot.selection.activeCell);
      if (checkbox && checkbox.state !== "invalid") return this.session.execute(checkbox.toggleCommand);
    }
    if (input.key === "Tab") return this.dispatch({ kind: "tab", backwards: input.shift });
    if (input.key === "F2" || (input.key === "Enter" && !input.shift)) return this.dispatch({ kind: "beginEdit" });
    if (input.key === "Escape") return this.dispatch({kind: "clearClipboard"});
    // Shift does not change clearing.
    if (findShortcut(WORKBOOK_GRID_SHORTCUTS, {...input, shift: false})?.commandId === "clear-content") return this.session.clearSelection("content");
    if (input.key.length === 1 && input.key !== " ") return this.dispatch({ kind: "beginEdit", input: input.key });
    return null;
  }

  /** The host identifies the event surface; spreadsheet meaning stays here.
   * A null result leaves native paste available to unrelated text controls. */
  handlePasteText(text: string, surface: "grid" | EditorSurface): Promise<WorkbookInteractionResult> | null {
    this.assertLive();
    if (surface === "grid") {
      if (this.state.keyboardTarget !== "grid" || this.session.snapshot().editing) return null;
      return this.dispatch({kind: "pasteText", text});
    }
    if (surface !== "cell" && surface !== "formulaBar") return null;
    if (this.session.snapshot().editing?.status !== "editing") return null;
    return this.dispatch({kind: "insertEditText", text});
  }

  handleCopyText(surface: "grid" | EditorSurface) {
    this.assertLive();
    if (surface !== "grid" || this.state.keyboardTarget !== "grid" || this.session.snapshot().editing) return null;
    return getWorkbookClipboardTextReadModel(this.session.snapshot());
  }

  handleCopyRange(surface: "grid" | EditorSurface) {
    this.assertLive();
    if (surface !== "grid" || this.state.keyboardTarget !== "grid" || this.session.snapshot().editing) return null;
    return this.session.copySelection();
  }

  handleCutRange(surface: "grid" | EditorSurface) {
    this.assertLive();
    if (surface !== "grid" || this.state.keyboardTarget !== "grid" || this.session.snapshot().editing) return null;
    return this.session.cutSelection();
  }

  exportClipboardDocuments() {
    this.assertLive();
    return this.session.exportClipboardDocuments();
  }

  handlePasteDocuments(input: unknown, surface: "grid" | EditorSurface): Promise<WorkbookInteractionResult> | null {
    this.assertLive();
    if (surface !== "grid" || this.state.keyboardTarget !== "grid" || this.session.snapshot().editing) return null;
    return this.session.pasteClipboardDocuments(input);
  }

  handlePasteCaptured(surface: "grid" | EditorSurface, clipboard: WorkbookClipboardReadModel): Promise<WorkbookInteractionResult> | null {
    this.assertLive();
    if (surface !== "grid" || this.state.keyboardTarget !== "grid" || this.session.snapshot().editing
      || this.session.snapshot().clipboard !== clipboard) return null;
    return this.session.pasteClipboard();
  }

  subscribe(listener: () => void): () => void {
    this.assertLive();
    this.listeners.add(listener);
    return () => { this.listeners.delete(listener); };
  }

  handleEditorKey(input: KeyInput, surface: EditorSurface): Promise<WorkbookInteractionResult> | null {
    this.assertLive();
    if (!this.session.snapshot().editing) return null;
    if (input.key === "Enter" && (input.meta || input.ctrl || input.alt)) return this.dispatch({kind: "insertEditText", text: "\n"});
    if (input.meta || input.ctrl || input.alt) return null;
    if (this.session.handleFormulaAssistKey(input.key)) return Promise.resolve(null);
    const directions: Record<string, WorkbookNavigationDirection> = {ArrowUp: "up", ArrowDown: "down", ArrowLeft: "left", ArrowRight: "right"};
    if (Object.hasOwn(directions, input.key) && this.session.moveFormulaReference(directions[input.key], input.shift)) return Promise.resolve(null);
    if (input.key === "Escape") return this.dispatch({ kind: "cancelEdit" });
    if (input.key === "Enter") return this.dispatch(surface === "formulaBar"
      ? { kind: "commitEdit" }
      : { kind: "commitEditAndNavigate", direction: input.shift ? "up" : "down" });
    if (input.key === "Tab" && surface === "cell") return this.dispatch({
      kind: "commitEditAndTab", backwards: input.shift,
    });
    return null;
  }

  dispose(): void {
    if (this.disposed) return;
    this.disposed = true;
    this.epoch++;
    this.unsubscribe();
    this.cellPointer = null;
    this.listeners.clear();
  }

  async dispatch(intent: WorkbookInteractionIntent): Promise<WorkbookInteractionResult> {
    this.assertLive();
    const epoch = ++this.epoch;
    this.clearCellSelectionPointer();
    this.clearFormulaReferencePointer();
    switch (intent.kind) {
      case "clearClipboard": this.session.cancelFormatPainter(); this.session.clearClipboard(); this.setKeyboardTarget("grid"); return null;
      case "pasteText": return this.session.pasteText(intent.text);
      case "tab": return this.session.tab(intent.backwards);
      case "selectAll": {
        const result = this.session.selectAll();
        if (result.ok) this.session.markReferencePickGesture();
        return !result.ok && result.code === "calculationLimit"
          ? {status: "rejected", code: "calculationLimit", message: "Current region selection exceeded the calculation limit."} : null;
      }
      case "selectEntire": this.session.selectEntire(intent.axis); this.session.markReferencePickGesture(); return null;
      case "navigate":
        this.session.navigate(intent.direction, intent.extend);
        return null;
      case "keyboardTarget":
        this.setKeyboardTarget(intent.target);
        return null;
      case "selectHeader":
        return this.finishEdit(this.session.selectHeader(intent.sheetId, intent.header, intent.extend, intent.add), epoch);
      case "selectCell": {
        const previousReference = this.session.snapshot().editing?.reference;
        const operation = this.session.selectCell(intent.sheetId, intent.cell, intent.extend, intent.add);
        const reference = this.session.snapshot().editing?.reference;
        if (this.epoch === epoch && reference && reference !== previousReference) this.setKeyboardTarget("editor");
        return this.finishEdit(operation, epoch);
      }
      case "beginEdit":
        this.session.beginEdit(intent.input);
        if (this.epoch === epoch && this.session.snapshot().editing) this.setKeyboardTarget("editor");
        return null;
      case "editInput":
        this.session.setEditInput(intent.input, intent.selectionStart, intent.selectionEnd);
        return null;
      case "editSelection":
        this.session.setEditSelection(intent.start, intent.end);
        return null;
      case "insertEditText":
        this.session.insertEditText(intent.text);
        return null;
      case "formulaAssistHover":
        this.session.setFormulaAssistIndex(intent.menu, intent.index);
        return null;
      case "formulaCompletion":
        this.session.applyFormulaCompletion(intent.key);
        return null;
      case "formulaSignatureOption":
        this.session.applyFormulaSignatureOption(intent.value);
        return null;
      case "cancelEdit":
        this.session.cancelEdit();
        if (this.epoch === epoch) this.setKeyboardTarget("grid");
        return null;
      case "selectTable": {
        if (this.session.canPickFormulaReference()) return null;
        const selection = this.session.snapshot().selection;
        const full = (intent.detail ?? 1) >= 2 || selection.ranges.length === 1
          && areBoundsEqual(normalizeBounds(selection.ranges[0]), normalizeBounds(intent.data));
        const range = full ? intent.full : intent.data;
        return this.dispatch({kind: "select", sheetId: intent.sheetId, selection: {activeCell: range.start,
          ranges: intent.add ? [...selection.ranges, range] : [range]}});
      }
      case "select": {
        const editing = this.session.snapshot().editing;
        if (editing && this.session.canPickFormulaReference()
          && intent.selection.ranges.length === 1
          && intent.selection.ranges[0].start.row === intent.selection.ranges[0].end.row
          && intent.selection.ranges[0].start.col === intent.selection.ranges[0].end.col
          && this.handleFormulaReferencePick(intent.sheetId, intent.selection.activeCell)) return null;
        if (editing?.status === "editing") {
          // Session captures the target and publishes it with the accepted edit.
          return this.finishEdit(this.session.commitEditAndSelect(intent.sheetId, intent.selection), epoch);
        }
        // A later pointer intent supersedes a pending edit's navigation target.
        this.session.select(intent.sheetId, intent.selection);
        if (this.epoch === epoch) this.setKeyboardTarget("grid");
        return null;
      }
      case "commitEdit":
        return this.finishEdit(this.session.commitEdit(), epoch);
      case "commitEditAndNavigate":
        return this.finishEdit(this.session.commitEditAndNavigate(intent.direction), epoch);
      case "commitEditAndTab":
        return this.finishEdit(this.session.commitEditAndTab(intent.backwards), epoch);
      case "undo": return this.session.undo();
      case "redo": return this.session.redo();
    }
  }

  private async finishEdit(operation: Promise<WorkbookInteractionResult>, epoch: number): Promise<WorkbookInteractionResult> {
    const result = await operation;
    if (!this.disposed && this.epoch === epoch && !this.session.snapshot().editing) {
      this.setKeyboardTarget("grid");
    }
    return result;
  }

  private assertLive(): void {
    if (this.disposed) throw new Error("Workbook interaction controller is disposed.");
  }

  private setKeyboardTarget(keyboardTarget: KeyboardTarget): void {
    if (this.disposed || this.state.keyboardTarget === keyboardTarget) return;
    this.setState({...this.state, keyboardTarget});
  }

  private setState(state: WorkbookInteractionState): void {
    if (this.disposed) return;
    this.state = Object.freeze(state);
    for (const listener of Array.from(this.listeners)) {
      try { listener(); }
      catch (error) { try { this.onListenerError(error); } catch { /* Reporting cannot reject an input. */ } }
    }
  }
}
