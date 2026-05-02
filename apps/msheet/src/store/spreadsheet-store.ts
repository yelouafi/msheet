import { create } from "zustand";
import type {
  BorderLineStyle,
  CellCoord,
  CellData,
  CellFormat,
  ConditionalFormatCondition,
  NamedRange,
  SelectionRange,
  SelectionState,
  Worksheet,
  WorksheetColorTarget,
  WorksheetFilterCriterion,
} from "@msheet/core/types";
import type { BorderPreset } from "@msheet/core/borders";
import {
  SpreadsheetInteractionController,
  type EditorSurface,
  type KeyboardTarget,
  type KeyInput,
  type PointerMode,
} from "@msheet/interaction";
import { SpreadsheetSession } from "@msheet/session";
import type {
  FilterCellDisplayResolver,
  FilterColumnValueType,
  FilterHeaderMenuModel,
  FilterHeaderModel,
  FormulaRef,
  FilterHeaderColorOption,
  FilterHeaderOption,
  FilterMenuConditionDraft,
  FilterMenuConditionOperator,
  FilterMenuConditionOperatorKey,
  FilterMenuDraftInput,
  FilterMenuDraftState,
  SessionState,
  SpreadsheetClipboardPayload,
  SpreadsheetPasteSpecialMode,
} from "@msheet/session";
import {
  SpreadsheetEngine,
  type PersistenceAdapter,
} from "@msheet/workbook";
import { FORMULA_FUNCTION_PACKS as FULL_PRESET_FORMULA_FUNCTION_PACKS } from "@msheet/formula-packs-full-preset";
import { loadState, debouncedSave } from "./persistence";
import { loadPersistedDisplayLanguage, savePersistedDisplayLanguage } from "./display-language-persistence";
import type { DateOrderPreference } from "@msheet/core/temporal";
import type { SpreadsheetSettings } from "@msheet/workbook";
import type { DisplayLanguageSetting } from "../ui/display-language";
import { normalizeDisplayLanguageSetting } from "../ui/display-language";

// ---------------------------------------------------------------------------
// Store interface — thin facade over the headless engine/session APIs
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
  undoStack: SessionState["undoStack"];
  redoStack: SessionState["redoStack"];

  // Clipboard
  clipboard: SessionState["clipboard"];
  clipboardMode: SessionState["clipboardMode"];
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
  formulaSignatureOptionIndex: number;
  conditionalFormatInputRefs: FormulaRef[];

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
  clearSelectedAll: () => void;
  formatSelectedCells: (format: Partial<CellFormat>) => void;
  addConditionalFormatRule: (
    condition: ConditionalFormatCondition,
    format: Partial<CellFormat>,
    ranges?: SelectionRange[],
    stopIfTrue?: boolean,
  ) => boolean;
  addCellValueConditionalFormatRule: (
    condition: ConditionalFormatCondition,
    format: Partial<CellFormat>,
    ranges?: SelectionRange[],
    stopIfTrue?: boolean,
  ) => boolean;
  addGreaterThanConditionalFormatRule: (
    value: number,
    format: Partial<CellFormat>,
    ranges?: SelectionRange[],
    stopIfTrue?: boolean,
  ) => boolean;
  updateConditionalFormatRule: (
    ruleId: string,
    condition: ConditionalFormatCondition,
    format: Partial<CellFormat>,
    ranges?: SelectionRange[],
    stopIfTrue?: boolean,
  ) => boolean;
  updateCellValueConditionalFormatRule: (
    ruleId: string,
    condition: ConditionalFormatCondition,
    format: Partial<CellFormat>,
    ranges?: SelectionRange[],
    stopIfTrue?: boolean,
  ) => boolean;
  updateGreaterThanConditionalFormatRule: (
    ruleId: string,
    value: number,
    format: Partial<CellFormat>,
    ranges?: SelectionRange[],
    stopIfTrue?: boolean,
  ) => boolean;
  duplicateConditionalFormatRule: (ruleId: string) => boolean;
  deleteConditionalFormatRule: (ruleId: string) => boolean;
  clearSelectedConditionalFormatRules: () => boolean;
  clearAllConditionalFormatRules: () => boolean;
  moveConditionalFormatRule: (ruleId: string, direction: "up" | "down") => boolean;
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
  getSelectionLabel: () => string;
  getSelectionNameBoxLabel: () => string;
  getFormulaArgumentSeparator: () => string;
  getFormulaBarDisplayValue: () => string;
  setFormulaAutocompleteIndex: (index: number) => void;
  setFormulaSignatureOptionIndex: (index: number) => void;
  applyFormulaAutocomplete: (index?: number) => boolean;
  applyFormulaSignatureOption: (value: string) => boolean;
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
  setConditionalFormatInputRefs: (refs: FormulaRef[]) => void;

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
  getFilterHeaderModel: (
    visibleColStart: number,
    visibleColEnd: number,
    resolveDisplayText: FilterCellDisplayResolver,
  ) => FilterHeaderModel | null;
  getFilterHeaderMenuModel: (
    col: number,
    resolveDisplayText: FilterCellDisplayResolver,
    blanksLabel?: string,
  ) => FilterHeaderMenuModel | null;
  getFilterConditionOperators: (
    columnValueType: FilterColumnValueType,
  ) => FilterMenuConditionOperator[];
  filterConditionOperatorNeedsValue: (operator: FilterMenuConditionOperatorKey) => boolean;
  getDefaultFilterConditionValueOperator: (
    columnValueType: FilterColumnValueType,
  ) => FilterMenuConditionOperator;
  getDefaultFilterMenuSelectedKeys: (options: FilterHeaderOption[]) => Set<string>;
  getInitialFilterMenuDraftState: (
    options: FilterHeaderOption[],
    filterColorOptions: FilterHeaderColorOption[],
    columnValueType: FilterColumnValueType,
    activeCriterion?: WorksheetFilterCriterion,
  ) => FilterMenuDraftState;
  isFilterConditionReady: (draft: FilterMenuConditionDraft) => boolean;
  buildFilterMenuCriterion: (
    draft: FilterMenuDraftInput,
    options: FilterHeaderOption[],
    filterColorOptions: FilterHeaderColorOption[],
    columnValueType: FilterColumnValueType,
  ) => WorksheetFilterCriterion | null | undefined;
  areFilterCriteriaEqual: (
    left: WorksheetFilterCriterion | null | undefined,
    right: WorksheetFilterCriterion | null | undefined,
  ) => boolean;
  canCreateRangeFilter: () => boolean;
  createRangeFilterFromSelection: () => boolean;
  canFilterBySelectedCellValue: () => boolean;
  filterBySelectedCellValue: () => boolean;
  sortFilterRangeByColumn: (col: number, order: "asc" | "desc") => boolean;
  sortFilterRangeByColor: (col: number, target: WorksheetColorTarget, color?: string) => boolean;
  setFilterColumnCriterion: (col: number, criterion: WorksheetFilterCriterion) => boolean;
  clearFilterColumn: (col: number) => boolean;
  canClearRangeFilters: () => boolean;
  clearRangeFilters: () => boolean;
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
    includeDefaultFormulaFunctionPacks: false,
    formulaFunctionPacks: FULL_PRESET_FORMULA_FUNCTION_PACKS,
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
      formulaSignatureOptionIndex: -1,
      showClipboardOverlay: false,
      conditionalFormatInputRefs: [],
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
  const resetFormulaSignatureOptions = () => set({ formulaSignatureOptionIndex: -1 });
  const resetFormulaAssist = () => set({
    formulaAutocompleteIndex: -1,
    formulaSignatureOptionIndex: -1,
  });

  const getFormulaAutocompleteResult = () => {
    const state = _get();
    if (state.formulaAutocompleteIndex < 0) return null;
    return session.getFormulaAutocompleteResult();
  };

  const getFormulaSignatureOptionState = () => {
    const state = _get();
    return session.getFormulaSignatureOptionState(state.formulaSignatureOptionIndex);
  };

  return {
    // Compose current document, session, and interaction state explicitly.
    ...composeStoreState(),
    showClipboardOverlay: false,
    formulaAutocompleteIndex: -1,
    formulaSignatureOptionIndex: -1,
    conditionalFormatInputRefs: [],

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
      const defined = session.defineNamedRange(name);
      if (defined) {
        hideClipboardOverlay();
      }
      return defined;
    },
    selectNamedRange: (name) => {
      const selected = session.selectNamedRange(name);
      if (!selected) return false;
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
    clearSelectedAll: () => {
      session.clearSelectedAll();
      hideClipboardOverlay();
    },
    formatSelectedCells: (format) => {
      session.formatSelectedCells(format);
      hideClipboardOverlay();
    },
    addConditionalFormatRule: (condition, format, ranges, stopIfTrue) => {
      const added = session.addConditionalFormatRule(condition, format, ranges, stopIfTrue);
      if (added) {
        hideClipboardOverlay();
      }
      return added;
    },
    addCellValueConditionalFormatRule: (condition, format, ranges, stopIfTrue) => {
      const added = session.addCellValueConditionalFormatRule(condition, format, ranges, stopIfTrue);
      if (added) {
        hideClipboardOverlay();
      }
      return added;
    },
    addGreaterThanConditionalFormatRule: (value, format, ranges, stopIfTrue) => {
      const added = session.addGreaterThanConditionalFormatRule(value, format, ranges, stopIfTrue);
      if (added) {
        hideClipboardOverlay();
      }
      return added;
    },
    updateConditionalFormatRule: (ruleId, condition, format, ranges, stopIfTrue) => {
      const updated = session.updateConditionalFormatRule(ruleId, condition, format, ranges, stopIfTrue);
      if (updated) {
        hideClipboardOverlay();
      }
      return updated;
    },
    updateCellValueConditionalFormatRule: (ruleId, condition, format, ranges, stopIfTrue) => {
      const updated = session.updateCellValueConditionalFormatRule(ruleId, condition, format, ranges, stopIfTrue);
      if (updated) {
        hideClipboardOverlay();
      }
      return updated;
    },
    updateGreaterThanConditionalFormatRule: (ruleId, value, format, ranges, stopIfTrue) => {
      const updated = session.updateGreaterThanConditionalFormatRule(ruleId, value, format, ranges, stopIfTrue);
      if (updated) {
        hideClipboardOverlay();
      }
      return updated;
    },
    duplicateConditionalFormatRule: (ruleId) => {
      const duplicated = session.duplicateConditionalFormatRule(ruleId);
      if (duplicated) {
        hideClipboardOverlay();
      }
      return duplicated;
    },
    deleteConditionalFormatRule: (ruleId) => {
      const deleted = session.deleteConditionalFormatRule(ruleId);
      if (deleted) {
        hideClipboardOverlay();
      }
      return deleted;
    },
    clearSelectedConditionalFormatRules: () => {
      const cleared = session.clearSelectedConditionalFormatRules();
      if (cleared) {
        hideClipboardOverlay();
      }
      return cleared;
    },
    clearAllConditionalFormatRules: () => {
      const cleared = session.clearAllConditionalFormatRules();
      if (cleared) {
        hideClipboardOverlay();
      }
      return cleared;
    },
    moveConditionalFormatRule: (ruleId, direction) => {
      const moved = session.moveConditionalFormatRule(ruleId, direction);
      if (moved) {
        hideClipboardOverlay();
      }
      return moved;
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
      resetFormulaAssist();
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
      resetFormulaAssist();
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
        resetFormulaAssist();
      } else {
        resetFormulaSignatureOptions();
      }
      hideClipboardOverlay();
    },
    commitEdit: () => {
      session.commitEdit();
      resetFormulaAssist();
      hideClipboardOverlay();
    },
    cancelEdit: () => {
      session.cancelEdit();
      resetFormulaAssist();
      hideClipboardOverlay();
    },
    focusGrid: () => interaction.focusGrid(),
    focusEditor: (start, end) => {
      interaction.focusEditor(start, end);
      resetFormulaAssist();
      hideClipboardOverlay();
    },
    insertText: (text) => {
      session.insertText(text);
      resetFormulaAssist();
      hideClipboardOverlay();
    },
    getSelectionLabel: () => session.getSelectionLabel(),
    getSelectionNameBoxLabel: () => session.getSelectionNameBoxLabel(),
    getFormulaArgumentSeparator: () => session.getFormulaArgumentSeparator(),
    getFormulaBarDisplayValue: () => session.getFormulaBarDisplayValue(),
    setFormulaAutocompleteIndex: (index) => {
      set({
        formulaAutocompleteIndex: Math.max(0, index),
        formulaSignatureOptionIndex: -1,
      });
    },
    setFormulaSignatureOptionIndex: (index) => {
      set({
        formulaSignatureOptionIndex: Math.max(0, index),
        formulaAutocompleteIndex: -1,
      });
    },
    applyFormulaAutocomplete: (index) => {
      const selectedIndex = index ?? _get().formulaAutocompleteIndex;
      if (selectedIndex < 0) return false;

      const applied = session.applyFormulaAutocomplete(selectedIndex);
      if (!applied) return false;
      resetFormulaAssist();
      hideClipboardOverlay();
      return true;
    },
    applyFormulaSignatureOption: (value) => {
      const applied = session.applyFormulaSignatureOption(value);
      if (!applied) return false;
      resetFormulaAssist();
      hideClipboardOverlay();
      return true;
    },
    dismissFormulaAutocomplete: () => {
      resetFormulaAutocomplete();
    },
    handleFormulaAutocompleteKey: (input) => {
      const result = getFormulaAutocompleteResult();
      if (result && result.suggestions.length > 0) {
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
      }

      const optionState = getFormulaSignatureOptionState();
      if (!optionState) return false;

      switch (input.key) {
        case "ArrowDown":
          _get().setFormulaSignatureOptionIndex(
            (optionState.activeIndex + 1) % optionState.options.length,
          );
          return true;
        case "ArrowUp":
          _get().setFormulaSignatureOptionIndex(
            (optionState.activeIndex + optionState.options.length - 1) % optionState.options.length,
          );
          return true;
        case "Enter":
        case "Tab":
          return _get().applyFormulaSignatureOption(
            optionState.options[optionState.activeIndex]?.value ?? "",
          );
        default:
          return false;
      }
    },
    handleGridKey: (input) => {
      const handled = interaction.handleGridKey(input);
      if (handled) {
        resetFormulaAssist();
        if (!shouldPreserveClipboardOverlayForGridKey(input)) {
          hideClipboardOverlay();
        }
      }
      return handled;
    },
    handleEditorKey: (input, surface) => {
      const handled = interaction.handleEditorKey(input, surface);
      if (handled) {
        resetFormulaAssist();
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
      resetFormulaAssist();
      hideClipboardOverlay();
    },

    isFormulaMode: () => session.isFormulaMode(),
    isAtRefInsertPoint: () => session.isAtRefInsertPoint(),
    insertFormulaRef: (coord) => {
      session.insertFormulaRef(coord);
      resetFormulaAssist();
      hideClipboardOverlay();
    },
    extendFormulaRef: (coord) => {
      session.extendFormulaRef(coord);
      resetFormulaAssist();
      hideClipboardOverlay();
    },
    moveFormulaRef: (dRow, dCol, extend) => {
      session.moveFormulaRef(dRow, dCol, extend);
      resetFormulaAssist();
      hideClipboardOverlay();
    },
    finishFormulaRef: () => {
      session.finishFormulaRef();
      resetFormulaAssist();
      hideClipboardOverlay();
    },
    setConditionalFormatInputRefs: (refs) => {
      set({
        conditionalFormatInputRefs: refs.map((ref) => ({
          ...ref,
          cells: ref.cells.map((cell) => ({ ...cell })),
        })),
      });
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
    getFilterHeaderModel: (visibleColStart, visibleColEnd, resolveDisplayText) =>
      session.getFilterHeaderModel(visibleColStart, visibleColEnd, resolveDisplayText),
    getFilterHeaderMenuModel: (col, resolveDisplayText, blanksLabel) =>
      session.getFilterHeaderMenuModel(col, resolveDisplayText, blanksLabel),
    getFilterConditionOperators: (columnValueType) =>
      session.getFilterConditionOperators(columnValueType),
    filterConditionOperatorNeedsValue: (operator) =>
      session.filterConditionOperatorNeedsValue(operator),
    getDefaultFilterConditionValueOperator: (columnValueType) =>
      session.getDefaultFilterConditionValueOperator(columnValueType),
    getDefaultFilterMenuSelectedKeys: (options) =>
      session.getDefaultFilterMenuSelectedKeys(options),
    getInitialFilterMenuDraftState: (options, filterColorOptions, columnValueType, activeCriterion) =>
      session.getInitialFilterMenuDraftState(options, filterColorOptions, columnValueType, activeCriterion),
    isFilterConditionReady: (draft) => session.isFilterConditionReady(draft),
    buildFilterMenuCriterion: (draft, options, filterColorOptions, columnValueType) =>
      session.buildFilterMenuCriterion(draft, options, filterColorOptions, columnValueType),
    areFilterCriteriaEqual: (left, right) =>
      session.areFilterCriteriaEqual(left, right),
    canCreateRangeFilter: () => session.canCreateRangeFilter(),
    createRangeFilterFromSelection: () => {
      const created = session.createRangeFilterFromSelection();
      if (created) {
        hideClipboardOverlay();
      }
      return created;
    },
    canFilterBySelectedCellValue: () => session.canFilterBySelectedCellValue(),
    filterBySelectedCellValue: () => {
      const filtered = session.filterBySelectedCellValue();
      if (filtered) {
        hideClipboardOverlay();
      }
      return filtered;
    },
    sortFilterRangeByColumn: (col, order) => {
      const sorted = session.sortFilterRangeByColumn(col, order);
      if (sorted) {
        hideClipboardOverlay();
      }
      return sorted;
    },
    sortFilterRangeByColor: (col, target, color) => {
      const sorted = session.sortFilterRangeByColor(col, target, color);
      if (sorted) {
        hideClipboardOverlay();
      }
      return sorted;
    },
    setFilterColumnCriterion: (col, criterion) => {
      const updated = session.setFilterColumnCriterion(col, criterion);
      if (updated) {
        hideClipboardOverlay();
      }
      return updated;
    },
    clearFilterColumn: (col) => {
      const cleared = session.clearFilterColumn(col);
      if (cleared) {
        hideClipboardOverlay();
      }
      return cleared;
    },
    canClearRangeFilters: () => session.canClearRangeFilters(),
    clearRangeFilters: () => {
      const cleared = session.clearRangeFilters();
      if (cleared) {
        hideClipboardOverlay();
      }
      return cleared;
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
