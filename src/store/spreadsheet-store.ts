import { create } from "zustand";
import type { BorderLineStyle, CellCoord, CellData, CellFormat, NamedRange, SelectionState, Worksheet } from "../engine/core/types";
import type { HistoryEntry } from "../engine/history";
import type { BorderPreset } from "../engine/formatting";
import {
  SpreadsheetInteractionController,
  type EditorSurface,
  type KeyboardTarget,
  type KeyInput,
  type PointerMode,
} from "../engine/InteractionController";
import { SpreadsheetSession } from "../engine/SpreadsheetSession";
import {
  SpreadsheetEngine,
  type SpreadsheetClipboard,
  type SpreadsheetClipboardPayload,
  type SpreadsheetPasteSpecialMode,
  type PersistenceAdapter,
} from "../engine/SpreadsheetEngine";
import { loadState, debouncedSave } from "./persistence";
import { loadPersistedDisplayLanguage, savePersistedDisplayLanguage } from "./display-language-persistence";
import type { DateOrderPreference } from "../engine/temporal";
import type { SpreadsheetSettings } from "../engine/settings";
import {
  applyFormulaAutocompleteSuggestion,
  getFormulaAutocomplete,
} from "../engine/formula/autocomplete";
import { getSelectionBounds } from "../engine/selection/selection-model";
import type { DisplayLanguageSetting } from "../ui/display-language";
import { normalizeDisplayLanguageSetting } from "../ui/display-language";

// ---------------------------------------------------------------------------
// Store interface — kept identical so UI components don't change
// ---------------------------------------------------------------------------
export interface SpreadsheetStore {
  // Data
  sheets: Record<string, Worksheet>;
  sheetOrder: string[];
  namedRanges: Record<string, NamedRange>;
  activeSheetId: string;
  config: { rows: number; cols: number };
  locale: string;
  functionLanguage: SpreadsheetSettings["functionLanguage"];
  displayLanguage: DisplayLanguageSetting;
  dateOrderPreference: DateOrderPreference;
  decimalSeparator: string;
  thousandsSeparator: string;
  currencySymbol: string;
  customColors: string[];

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
  nextBorderColor: string;
  nextBorderWidth: number;
  nextBorderLineStyle: BorderLineStyle;

  // Headless interaction state
  keyboardTarget: KeyboardTarget;
  pointerMode: PointerMode;
  editorSelectionStart: number;
  editorSelectionEnd: number;
  formulaAutocompleteIndex: number;

  // Cell actions
  setCellInput: (row: number, col: number, input: string) => void;
  setDateOrderPreference: (value: DateOrderPreference) => void;
  setSettings: (settings: Partial<SpreadsheetSettings>) => void;
  setDisplayLanguage: (value: DisplayLanguageSetting) => void;
  rememberCustomColor: (color: string) => void;
  defineNamedRange: (name: string) => boolean;
  selectNamedRange: (name: string) => boolean;
  clearSelectedCells: () => void;
  clearSelectedFormatting: () => void;
  formatSelectedCells: (format: Partial<CellFormat>) => void;
  setNextBorderColor: (color: string) => void;
  setNextBorderWidth: (width: number) => void;
  setNextBorderLineStyle: (lineStyle: BorderLineStyle) => void;
  applyBorderPreset: (preset: BorderPreset) => void;
  mergeSelectedCells: () => void;
  mergeSelectedCellsHorizontally: () => void;
  mergeSelectedCellsVertically: () => void;
  splitSelectedCells: () => void;

  // Selection actions
  setActiveCell: (coord: CellCoord) => void;
  setSelection: (anchor: CellCoord, extent: CellCoord) => void;
  addSelectionRange: (anchor: CellCoord, extent?: CellCoord) => void;
  extendSelection: (extent: CellCoord) => void;
  autofillSelectionTo: (coord: CellCoord) => void;

  // Editing actions
  startEditing: (initialValue?: string) => void;
  setEditValue: (value: string) => void;
  setEditCursorPos: (pos: number) => void;
  setEditorSelection: (start: number, end?: number, preserveFormulaAutocomplete?: boolean) => void;
  commitEdit: () => void;
  cancelEdit: () => void;
  focusGrid: () => void;
  focusEditor: (start?: number, end?: number) => void;
  insertText: (text: string) => void;
  setFormulaAutocompleteIndex: (index: number) => void;
  applyFormulaAutocomplete: (index?: number) => boolean;
  dismissFormulaAutocomplete: () => void;
  handleFormulaAutocompleteKey: (input: Pick<KeyInput, "key">) => boolean;
  handleGridKey: (input: KeyInput) => boolean;
  handleEditorKey: (input: KeyInput, surface: EditorSurface) => boolean;
  pointerDownOnCell: (coord: CellCoord, shift?: boolean, additive?: boolean) => void;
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
  hideRows: () => void;
  showHiddenRows: () => void;
  hideColumns: () => void;
  showHiddenColumns: () => void;
  insertRowsAbove: () => void;
  insertRowsBelow: () => void;
  deleteRows: () => void;
  insertColumnsLeft: () => void;
  insertColumnsRight: () => void;
  deleteColumns: () => void;

  // Clipboard actions
  copy: () => void;
  cut: () => void;
  paste: () => void;
  dismissClipboardOverlay: () => void;
  copySelectionAsTSV: () => string;
  getClipboardPayload: () => SpreadsheetClipboardPayload | null;
  pasteText: (text: string) => void;
  pasteClipboardPayload: (payload: SpreadsheetClipboardPayload) => void;
  pasteSpecial: (mode: SpreadsheetPasteSpecialMode) => void;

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
  locale?: string;
  functionLanguage?: SpreadsheetSettings["functionLanguage"];
  displayLanguage?: DisplayLanguageSetting;
  dateOrderPreference?: DateOrderPreference;
  decimalSeparator?: string;
  thousandsSeparator?: string;
  currencySymbol?: string;
}

function createRuntime(options: RuntimeOptions) {
  const engine = new SpreadsheetEngine({
    persistence: options.persistence,
    rows: options.rows,
    cols: options.cols,
    locale: options.locale,
    functionLanguage: options.functionLanguage,
    dateOrderPreference: options.dateOrderPreference,
    decimalSeparator: options.decimalSeparator,
    thousandsSeparator: options.thousandsSeparator,
    currencySymbol: options.currencySymbol,
  });
  const session = new SpreadsheetSession(engine);
  const interaction = new SpreadsheetInteractionController(session);
  return { engine, session, interaction };
}

function shouldPreserveClipboardOverlayForGridKey(input: KeyInput): boolean {
  const { key, shift = false, meta = false, ctrl = false, alt = false } = input;
  if (alt) return false;
  if (key === "ArrowUp" || key === "ArrowDown" || key === "ArrowLeft" || key === "ArrowRight") {
    return true;
  }
  if (key === "Tab") return true;
  if (key === "Enter" && shift && !meta && !ctrl) return true;
  return false;
}

// ---------------------------------------------------------------------------
// Shared engine instance
// ---------------------------------------------------------------------------
let { engine, session, interaction } = createRuntime({
  persistence: localStorageAdapter,
});
let displayLanguageSetting = loadPersistedDisplayLanguage();

let syncStoreState: ((partial: Partial<SpreadsheetStore>) => void) | null = null;
let detachRuntimeListeners = () => {};

type StoreSnapshot = Pick<
  SpreadsheetStore,
  | "sheets"
  | "sheetOrder"
  | "namedRanges"
  | "config"
  | "locale"
  | "functionLanguage"
  | "displayLanguage"
  | "dateOrderPreference"
  | "decimalSeparator"
  | "thousandsSeparator"
  | "currencySymbol"
  | "customColors"
  | "activeSheetId"
  | "selection"
  | "editingCell"
  | "editingSheetId"
  | "editValue"
  | "editCursorPos"
  | "formulaRefAnchor"
  | "formulaRefCurrent"
  | "formulaRefSheetId"
  | "formulaRefInsertPos"
  | "formulaRefLength"
  | "undoStack"
  | "redoStack"
  | "clipboard"
  | "clipboardMode"
  | "nextBorderColor"
  | "nextBorderWidth"
  | "nextBorderLineStyle"
  | "keyboardTarget"
  | "pointerMode"
  | "editorSelectionStart"
  | "editorSelectionEnd"
>;

function composeStoreState(): StoreSnapshot {
  const document = engine.getState();
  const runtime = session.getState();
  const interactionState = interaction.getState();
  const settings = engine.getSettings();
  return {
    sheets: document.sheets,
    sheetOrder: document.sheetOrder,
    namedRanges: document.namedRanges,
    config: document.config,
    locale: engine.getLocale() ?? new Intl.DateTimeFormat().resolvedOptions().locale,
    functionLanguage: settings.functionLanguage,
    displayLanguage: displayLanguageSetting,
    dateOrderPreference: settings.dateOrderPreference,
    decimalSeparator: settings.decimalSeparator,
    thousandsSeparator: settings.thousandsSeparator,
    currencySymbol: settings.currencySymbol,
    customColors: engine.getCustomColors(),
    activeSheetId: runtime.activeSheetId,
    selection: runtime.selection,
    editingCell: runtime.editingCell,
    editingSheetId: runtime.editingSheetId,
    editValue: runtime.editValue,
    editCursorPos: runtime.editCursorPos,
    formulaRefAnchor: runtime.formulaRefAnchor,
    formulaRefCurrent: runtime.formulaRefCurrent,
    formulaRefSheetId: runtime.formulaRefSheetId,
    formulaRefInsertPos: runtime.formulaRefInsertPos,
    formulaRefLength: runtime.formulaRefLength,
    undoStack: runtime.undoStack,
    redoStack: runtime.redoStack,
    clipboard: runtime.clipboard,
    clipboardMode: runtime.clipboardMode,
    nextBorderColor: runtime.nextBorderColor,
    nextBorderWidth: runtime.nextBorderWidth,
    nextBorderLineStyle: runtime.nextBorderLineStyle,
    keyboardTarget: interactionState.keyboardTarget,
    pointerMode: interactionState.pointerMode,
    editorSelectionStart: runtime.editorSelectionStart,
    editorSelectionEnd: runtime.editorSelectionEnd,
  };
}

function attachRuntimeListeners(set: (partial: Partial<SpreadsheetStore>) => void) {
  detachRuntimeListeners();
  const sync = () => set(composeStoreState());
  const unsubscribers = [
    engine.subscribe(sync),
    session.subscribe(sync),
    interaction.subscribe(sync),
  ];
  detachRuntimeListeners = () => {
    for (const unsubscribe of unsubscribers) unsubscribe();
  };
}

export function resetSpreadsheetStore(options: Partial<RuntimeOptions> = {}): void {
  detachRuntimeListeners();
  displayLanguageSetting = options.displayLanguage === undefined
    ? loadPersistedDisplayLanguage()
    : normalizeDisplayLanguageSetting(options.displayLanguage);
  ({ engine, session, interaction } = createRuntime({
    persistence: options.persistence ?? null,
    rows: options.rows,
    cols: options.cols,
    locale: options.locale,
    functionLanguage: options.functionLanguage,
    dateOrderPreference: options.dateOrderPreference,
    decimalSeparator: options.decimalSeparator,
    thousandsSeparator: options.thousandsSeparator,
    currencySymbol: options.currencySymbol,
  }));

  if (syncStoreState) {
    attachRuntimeListeners(syncStoreState);
    useSpreadsheetStore.setState({
      ...composeStoreState(),
      formulaAutocompleteIndex: -1,
      showClipboardOverlay: false,
    });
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

  const hideClipboardOverlay = () => set({ showClipboardOverlay: false });
  const showClipboardOverlay = () => set({ showClipboardOverlay: true });
  const resetFormulaAutocomplete = () => set({ formulaAutocompleteIndex: -1 });

  const getFormulaAutocompleteResult = () => {
    const state = _get();
    if (state.formulaAutocompleteIndex < 0) return null;
    if (state.formulaRefAnchor) return null;
    if (state.editorSelectionStart !== state.editorSelectionEnd) return null;

    return getFormulaAutocomplete(state.editValue, state.editorSelectionEnd, {
      locale: state.locale,
      functionLanguage: state.functionLanguage,
      decimalSeparator: state.decimalSeparator,
      namedRanges: state.namedRanges,
      sheetNames: Object.fromEntries(
        Object.entries(state.sheets).map(([sheetId, sheet]) => [sheetId, sheet.name]),
      ),
    });
  };

  return {
    // Compose current document, session, and interaction state explicitly.
    ...composeStoreState(),
    showClipboardOverlay: false,
    formulaAutocompleteIndex: -1,

    // Delegate every action to engine
    setCellInput: (row, col, input) => {
      engine.setCellInput(session.getState().activeSheetId, row, col, input);
      hideClipboardOverlay();
    },
    setDateOrderPreference: (value) => {
      engine.setDateOrderPreference(value);
      hideClipboardOverlay();
    },
    setSettings: (settings) => {
      engine.setSettings(settings);
      hideClipboardOverlay();
    },
    setDisplayLanguage: (value) => {
      displayLanguageSetting = normalizeDisplayLanguageSetting(value);
      savePersistedDisplayLanguage(displayLanguageSetting);
      set({ displayLanguage: displayLanguageSetting });
      hideClipboardOverlay();
    },
    rememberCustomColor: (color) => {
      engine.rememberCustomColor(color);
      hideClipboardOverlay();
    },
    defineNamedRange: (name) => {
      const { selection, activeSheetId } = session.getState();
      if (selection.ranges.length !== 1) return false;

      const bounds = getSelectionBounds(selection);
      const existing = engine.getNamedRange(name);
      const matchesExistingTarget = existing
        && existing.sheetId === activeSheetId
        && existing.start.row === bounds.topLeft.row
        && existing.start.col === bounds.topLeft.col
        && existing.end.row === bounds.bottomRight.row
        && existing.end.col === bounds.bottomRight.col;
      if (existing && !matchesExistingTarget) {
        return false;
      }

      const defined = engine.defineNamedRange(name, {
        sheetId: activeSheetId,
        start: bounds.topLeft,
        end: bounds.bottomRight,
      });
      if (defined) {
        hideClipboardOverlay();
      }
      return defined;
    },
    selectNamedRange: (name) => {
      const namedRange = engine.getNamedRange(name);
      if (!namedRange || !engine.getSheet(namedRange.sheetId)) return false;

      if (session.getState().activeSheetId !== namedRange.sheetId) {
        session.setActiveSheet(namedRange.sheetId);
      }
      session.setSelection(namedRange.start, namedRange.end);
      interaction.focusGrid();
      hideClipboardOverlay();
      return true;
    },
    clearSelectedCells: () => {
      session.clearSelection();
      hideClipboardOverlay();
    },
    clearSelectedFormatting: () => {
      session.clearSelectedFormatting();
      hideClipboardOverlay();
    },
    formatSelectedCells: (format) => {
      session.formatSelectedCells(format);
      hideClipboardOverlay();
    },
    setNextBorderColor: (color) => {
      session.setNextBorderColor(color);
      hideClipboardOverlay();
    },
    setNextBorderWidth: (width) => {
      session.setNextBorderWidth(width);
      hideClipboardOverlay();
    },
    setNextBorderLineStyle: (lineStyle) => {
      session.setNextBorderLineStyle(lineStyle);
      hideClipboardOverlay();
    },
    applyBorderPreset: (preset) => {
      session.applyBorderPreset(preset);
      hideClipboardOverlay();
    },
    mergeSelectedCells: () => {
      session.mergeSelection();
      hideClipboardOverlay();
    },
    mergeSelectedCellsHorizontally: () => {
      session.mergeSelection("horizontal");
      hideClipboardOverlay();
    },
    mergeSelectedCellsVertically: () => {
      session.mergeSelection("vertical");
      hideClipboardOverlay();
    },
    splitSelectedCells: () => {
      session.splitSelection();
      hideClipboardOverlay();
    },

    setActiveCell: (coord) => {
      session.setActiveCell(coord);
      interaction.focusGrid();
    },
    setSelection: (anchor, extent) => {
      session.setSelection(anchor, extent);
    },
    addSelectionRange: (anchor, extent) => {
      session.addSelectionRange(anchor, extent);
    },
    extendSelection: (extent) => {
      session.extendSelection(extent);
    },
    autofillSelectionTo: (coord) => {
      session.autofillSelectionTo(coord);
      hideClipboardOverlay();
    },

    startEditing: (initialValue?) => {
      session.startEditing(initialValue);
      interaction.focusEditor();
      resetFormulaAutocomplete();
      hideClipboardOverlay();
    },
    setEditValue: (value) => {
      session.setEditValue(value);
      hideClipboardOverlay();
    },
    setEditCursorPos: (pos) => {
      const state = _get();
      if (state.editorSelectionStart === pos && state.editorSelectionEnd === pos) {
        return;
      }
      session.setEditorSelection(pos, pos);
      resetFormulaAutocomplete();
      hideClipboardOverlay();
    },
    setEditorSelection: (start, end, preserveFormulaAutocomplete = false) => {
      const nextEnd = end ?? start;
      const state = _get();
      if (state.editorSelectionStart === start && state.editorSelectionEnd === nextEnd) {
        return;
      }
      session.setEditorSelection(start, nextEnd);
      if (!preserveFormulaAutocomplete) {
        resetFormulaAutocomplete();
      }
      hideClipboardOverlay();
    },
    commitEdit: () => {
      session.commitEdit();
      resetFormulaAutocomplete();
      hideClipboardOverlay();
    },
    cancelEdit: () => {
      session.cancelEdit();
      resetFormulaAutocomplete();
      hideClipboardOverlay();
    },
    focusGrid: () => interaction.focusGrid(),
    focusEditor: (start, end) => {
      interaction.focusEditor(start, end);
      resetFormulaAutocomplete();
      hideClipboardOverlay();
    },
    insertText: (text) => {
      session.insertText(text);
      resetFormulaAutocomplete();
      hideClipboardOverlay();
    },
    setFormulaAutocompleteIndex: (index) => {
      set({ formulaAutocompleteIndex: Math.max(0, index) });
    },
    applyFormulaAutocomplete: (index) => {
      const result = getFormulaAutocompleteResult();
      if (!result || result.suggestions.length === 0) return false;

      const suggestionIndex = Math.max(
        0,
        Math.min(
          result.suggestions.length - 1,
          index ?? _get().formulaAutocompleteIndex,
        ),
      );
      const suggestion = result.suggestions[suggestionIndex];
      if (!suggestion) return false;

      const applied = applyFormulaAutocompleteSuggestion(_get().editValue, suggestion, result);
      session.setEditValue(applied.value);
      session.setEditorSelection(applied.cursor, applied.cursor);
      resetFormulaAutocomplete();
      hideClipboardOverlay();
      return true;
    },
    dismissFormulaAutocomplete: () => {
      set({ formulaAutocompleteIndex: -1 });
    },
    handleFormulaAutocompleteKey: (input) => {
      const result = getFormulaAutocompleteResult();
      if (!result || result.suggestions.length === 0) return false;

      switch (input.key) {
        case "ArrowDown":
          set((state) => ({
            formulaAutocompleteIndex: (state.formulaAutocompleteIndex + 1) % result.suggestions.length,
          }));
          return true;
        case "ArrowUp":
          set((state) => ({
            formulaAutocompleteIndex:
              (state.formulaAutocompleteIndex + result.suggestions.length - 1) % result.suggestions.length,
          }));
          return true;
        case "Enter":
        case "Tab":
          return _get().applyFormulaAutocomplete();
        case "Escape":
          _get().dismissFormulaAutocomplete();
          return true;
        default:
          return false;
      }
    },
    handleGridKey: (input) => {
      const handled = interaction.handleGridKey(input);
      if (handled) {
        resetFormulaAutocomplete();
        if (!shouldPreserveClipboardOverlayForGridKey(input)) {
          hideClipboardOverlay();
        }
      }
      return handled;
    },
    handleEditorKey: (input, surface) => {
      const handled = interaction.handleEditorKey(input, surface);
      if (handled) {
        resetFormulaAutocomplete();
        hideClipboardOverlay();
      }
      return handled;
    },
    pointerDownOnCell: (coord, shift, additive) => {
      interaction.pointerDownOnCell(coord, shift, additive);
    },
    pointerMoveToCell: (coord) => interaction.pointerMoveToCell(coord),
    pointerUp: () => interaction.pointerUp(),
    doubleClickCell: (coord) => {
      session.doubleClickCell(coord);
      interaction.focusEditor();
      resetFormulaAutocomplete();
      hideClipboardOverlay();
    },

    isFormulaMode: () => session.isFormulaMode(),
    isAtRefInsertPoint: () => session.isAtRefInsertPoint(),
    insertFormulaRef: (coord) => {
      session.insertFormulaRef(coord);
      resetFormulaAutocomplete();
      hideClipboardOverlay();
    },
    extendFormulaRef: (coord) => {
      session.extendFormulaRef(coord);
      resetFormulaAutocomplete();
      hideClipboardOverlay();
    },
    moveFormulaRef: (dRow, dCol, extend) => {
      session.moveFormulaRef(dRow, dCol, extend);
      resetFormulaAutocomplete();
      hideClipboardOverlay();
    },
    finishFormulaRef: () => {
      session.finishFormulaRef();
      resetFormulaAutocomplete();
      hideClipboardOverlay();
    },

    addSheet: () => {
      session.addSheet();
      hideClipboardOverlay();
    },
    removeSheet: (sheetId) => {
      session.removeSheet(sheetId);
      hideClipboardOverlay();
    },
    renameSheet: (sheetId, name) => {
      session.renameSheet(sheetId, name);
      hideClipboardOverlay();
    },
    setActiveSheet: (sheetId) => {
      session.setActiveSheet(sheetId);
    },

    setColumnWidth: (col, width) => {
      session.setColumnWidth(col, width);
      hideClipboardOverlay();
    },
    setRowHeight: (row, height) => {
      session.setRowHeight(row, height);
      hideClipboardOverlay();
    },
    hideRows: () => {
      session.hideRows();
      hideClipboardOverlay();
    },
    showHiddenRows: () => {
      session.showHiddenRows();
      hideClipboardOverlay();
    },
    hideColumns: () => {
      session.hideColumns();
      hideClipboardOverlay();
    },
    showHiddenColumns: () => {
      session.showHiddenColumns();
      hideClipboardOverlay();
    },
    insertRowsAbove: () => {
      session.insertRowsAbove();
      hideClipboardOverlay();
    },
    insertRowsBelow: () => {
      session.insertRowsBelow();
      hideClipboardOverlay();
    },
    deleteRows: () => {
      session.deleteRows();
      hideClipboardOverlay();
    },
    insertColumnsLeft: () => {
      session.insertColumnsLeft();
      hideClipboardOverlay();
    },
    insertColumnsRight: () => {
      session.insertColumnsRight();
      hideClipboardOverlay();
    },
    deleteColumns: () => {
      session.deleteColumns();
      hideClipboardOverlay();
    },

    copy: () => {
      session.copy();
      showClipboardOverlay();
    },
    cut: () => {
      session.cut();
      showClipboardOverlay();
    },
    paste: () => {
      session.paste();
      hideClipboardOverlay();
    },
    dismissClipboardOverlay: () => hideClipboardOverlay(),
    copySelectionAsTSV: () => session.copySelectionAsTSV(),
    getClipboardPayload: () => session.getClipboardPayload(),
    pasteText: (text) => {
      session.pasteText(text);
      hideClipboardOverlay();
    },
    pasteClipboardPayload: (payload) => {
      session.pasteClipboardPayload(payload);
      hideClipboardOverlay();
    },
    pasteSpecial: (mode) => {
      session.pasteSpecial(mode);
      hideClipboardOverlay();
    },

    undo: () => {
      session.undo();
      hideClipboardOverlay();
    },
    redo: () => {
      session.redo();
      hideClipboardOverlay();
    },

    getActiveSheet: () => session.getActiveSheet(),
    getCellData: (sheetId, row, col) => session.getCellData(sheetId, row, col),
  };
});
