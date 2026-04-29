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
import { cellKey, parseKey } from "@msheet/core/cell-address";
import type { HistoryEntry } from "@msheet/engine/history";
import type { BorderPreset } from "@msheet/engine/formatting";
import {
  SpreadsheetInteractionController,
  type EditorSurface,
  type KeyboardTarget,
  type KeyInput,
  type PointerMode,
} from "@msheet/engine/InteractionController";
import { SpreadsheetSession } from "@msheet/engine/SpreadsheetSession";
import {
  SpreadsheetEngine,
  type SpreadsheetClipboard,
  type SpreadsheetClipboardPayload,
  type SpreadsheetPasteSpecialMode,
  type PersistenceAdapter,
} from "@msheet/engine/SpreadsheetEngine";
import { BUILTIN_FORMULA_FUNCTION_PACKS } from "@msheet/engine/formula/builtin-function-pack";
import { LOOKUP_FORMULA_FUNCTION_PACK } from "@msheet/formula-pack-lookup";
import { MATH_FORMULA_FUNCTION_PACK } from "@msheet/formula-pack-math";
import { loadState, debouncedSave } from "./persistence";
import { loadPersistedDisplayLanguage, savePersistedDisplayLanguage } from "./display-language-persistence";
import type { DateOrderPreference } from "@msheet/core/temporal";
import type { SpreadsheetSettings } from "@msheet/engine/settings";
import {
  applyFormulaAutocompleteSuggestion,
  getFormulaAutocomplete,
} from "@msheet/engine/formula/autocomplete";
import type { FormulaRef } from "@msheet/engine/formula/ref-highlight";
import {
  applyFormulaSignatureOption,
  getFormulaSignatureHelp,
  resolveFormulaSignatureOptionIndex,
} from "@msheet/engine/formula/signature-help";
import { criterionForCell } from "@msheet/engine/filters";
import { getSelectionBounds } from "@msheet/engine/selection/selection-model";
import { areBoundsEqual, normalizeBounds, type RectBounds } from "@msheet/engine/merge-model";
import type { DisplayLanguageSetting } from "../ui/display-language";
import { normalizeDisplayLanguageSetting } from "../ui/display-language";

interface SelectedCellFilterRequest {
  bounds: RectBounds;
  col: number;
  criterion: WorksheetFilterCriterion;
}

function cellHasContent(cell: CellData | undefined): cell is CellData {
  return !!cell && (cell.input.trim() !== "" || cell.value !== null);
}

function getUsedBounds(
  sheet: Worksheet,
  config: { rows: number; cols: number },
): RectBounds | null {
  let minRow = Number.POSITIVE_INFINITY;
  let minCol = Number.POSITIVE_INFINITY;
  let maxRow = -1;
  let maxCol = -1;

  for (const [key, cell] of Object.entries(sheet.cells)) {
    if (!cellHasContent(cell)) continue;
    const coord = parseKey(key);
    if (
      coord.row < 0
      || coord.col < 0
      || coord.row >= config.rows
      || coord.col >= config.cols
    ) {
      continue;
    }

    minRow = Math.min(minRow, coord.row);
    minCol = Math.min(minCol, coord.col);
    maxRow = Math.max(maxRow, coord.row);
    maxCol = Math.max(maxCol, coord.col);
  }

  if (maxRow < 0 || maxCol < 0) return null;

  return {
    topLeft: { row: minRow, col: minCol },
    bottomRight: { row: maxRow, col: maxCol },
  };
}

function rowHasContent(
  sheet: Worksheet,
  row: number,
  startCol: number,
  endCol: number,
): boolean {
  for (let col = startCol; col <= endCol; col += 1) {
    if (cellHasContent(sheet.cells[cellKey(row, col)])) {
      return true;
    }
  }
  return false;
}

function columnHasContent(
  sheet: Worksheet,
  col: number,
  startRow: number,
  endRow: number,
): boolean {
  for (let row = startRow; row <= endRow; row += 1) {
    if (cellHasContent(sheet.cells[cellKey(row, col)])) {
      return true;
    }
  }
  return false;
}

function boundsHaveContent(sheet: Worksheet, bounds: RectBounds): boolean {
  for (let row = bounds.topLeft.row; row <= bounds.bottomRight.row; row += 1) {
    if (rowHasContent(sheet, row, bounds.topLeft.col, bounds.bottomRight.col)) {
      return true;
    }
  }
  return false;
}

function getCurrentRegionBounds(
  sheet: Worksheet,
  activeCell: CellCoord,
  config: { rows: number; cols: number },
): RectBounds | null {
  if (
    activeCell.row < 0
    || activeCell.col < 0
    || activeCell.row >= config.rows
    || activeCell.col >= config.cols
  ) {
    return null;
  }

  const bounds: RectBounds = {
    topLeft: { ...activeCell },
    bottomRight: { ...activeCell },
  };

  let changed = true;
  while (changed) {
    changed = false;

    while (
      bounds.topLeft.row > 0
      && rowHasContent(sheet, bounds.topLeft.row - 1, bounds.topLeft.col, bounds.bottomRight.col)
    ) {
      bounds.topLeft.row -= 1;
      changed = true;
    }

    while (
      bounds.bottomRight.row + 1 < config.rows
      && rowHasContent(sheet, bounds.bottomRight.row + 1, bounds.topLeft.col, bounds.bottomRight.col)
    ) {
      bounds.bottomRight.row += 1;
      changed = true;
    }

    while (
      bounds.topLeft.col > 0
      && columnHasContent(sheet, bounds.topLeft.col - 1, bounds.topLeft.row, bounds.bottomRight.row)
    ) {
      bounds.topLeft.col -= 1;
      changed = true;
    }

    while (
      bounds.bottomRight.col + 1 < config.cols
      && columnHasContent(sheet, bounds.bottomRight.col + 1, bounds.topLeft.row, bounds.bottomRight.row)
    ) {
      bounds.bottomRight.col += 1;
      changed = true;
    }
  }

  return boundsHaveContent(sheet, bounds) ? bounds : null;
}

function isFilterableBounds(bounds: RectBounds, activeCell: CellCoord): boolean {
  return (
    activeCell.row > bounds.topLeft.row
    && activeCell.row <= bounds.bottomRight.row
    && activeCell.col >= bounds.topLeft.col
    && activeCell.col <= bounds.bottomRight.col
  );
}

function getSelectedRangeFilterBounds(selection: SelectionState): RectBounds | null {
  if (selection.ranges.length !== 1) return null;

  const bounds = normalizeBounds(getSelectionBounds(selection));
  return bounds.topLeft.row < bounds.bottomRight.row ? bounds : null;
}

function getCreatableRangeFilterBounds(
  sheet: Worksheet,
  selection: SelectionState,
  config: { rows: number; cols: number },
): RectBounds | null {
  const selectedBounds = getSelectedRangeFilterBounds(selection);
  if (selectedBounds) {
    return selectedBounds;
  }

  if (selection.ranges.length !== 1) return null;

  const currentRegionBounds = getCurrentRegionBounds(sheet, selection.activeCell, config);
  if (!currentRegionBounds) return null;

  return currentRegionBounds.topLeft.row < currentRegionBounds.bottomRight.row
    ? currentRegionBounds
    : null;
}

function getSelectedCellFilterRequest(
  sheet: Worksheet,
  selection: SelectionState,
  config: { rows: number; cols: number },
): SelectedCellFilterRequest | null {
  const activeCell = selection.activeCell;
  const criterion = criterionForCell(sheet.cells[cellKey(activeCell.row, activeCell.col)]);
  if (selection.ranges.length === 1) {
    const selectedBounds = getSelectionBounds(selection);
    if (isFilterableBounds(selectedBounds, activeCell)) {
      return {
        bounds: selectedBounds,
        col: activeCell.col,
        criterion,
      };
    }
  }

  const existingFilterBounds = sheet.filters ? normalizeBounds(sheet.filters.range) : null;
  if (existingFilterBounds && isFilterableBounds(existingFilterBounds, activeCell)) {
    return {
      bounds: existingFilterBounds,
      col: activeCell.col,
      criterion,
    };
  }

  const currentRegionBounds = getCurrentRegionBounds(sheet, activeCell, config);
  if (currentRegionBounds && isFilterableBounds(currentRegionBounds, activeCell)) {
    return {
      bounds: currentRegionBounds,
      col: activeCell.col,
      criterion,
    };
  }

  const usedBounds = getUsedBounds(sheet, config);
  if (!usedBounds || !isFilterableBounds(usedBounds, activeCell)) {
    return null;
  }

  return {
    bounds: usedBounds,
    col: activeCell.col,
    criterion,
  };
}

function canCreateRangeFilterFromSelection(
  sheet: Worksheet | undefined,
  selection: SelectionState,
  config: { rows: number; cols: number },
): boolean {
  if (!sheet) return false;
  const bounds = getCreatableRangeFilterBounds(sheet, selection, config);
  if (!bounds) return false;

  const existingBounds = sheet.filters ? normalizeBounds(sheet.filters.range) : null;
  if (!existingBounds) return true;
  if (!areBoundsEqual(existingBounds, bounds)) return true;
  return Object.keys(sheet.filters?.criteria ?? {}).length > 0;
}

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

const APP_FORMULA_FUNCTION_PACK_OVERRIDES = new Map(
  [
    LOOKUP_FORMULA_FUNCTION_PACK,
    MATH_FORMULA_FUNCTION_PACK,
  ].map((pack) => [pack.name, pack]),
);

const APP_FORMULA_FUNCTION_PACKS = BUILTIN_FORMULA_FUNCTION_PACKS.map((pack) => (
  APP_FORMULA_FUNCTION_PACK_OVERRIDES.get(pack.name) ?? pack
));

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
    includeBuiltinFormulaFunctionPacks: false,
    formulaFunctionPacks: APP_FORMULA_FUNCTION_PACKS,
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
    if (state.formulaRefAnchor) return null;
    if (state.editorSelectionStart !== state.editorSelectionEnd) return null;

    return getFormulaAutocomplete(state.editValue, state.editorSelectionEnd, {
      locale: state.locale,
      functionLanguage: state.functionLanguage,
      decimalSeparator: state.decimalSeparator,
      namedRanges: state.namedRanges,
      functionRegistry: engine.getFormulaFunctionRegistry(),
      sheetNames: Object.fromEntries(
        Object.entries(state.sheets).map(([sheetId, sheet]) => [sheetId, sheet.name]),
      ),
    });
  };

  const getFormulaSignatureHelpResult = () => {
    const state = _get();
    return getFormulaSignatureHelp(state.editValue, state.editorSelectionEnd, {
      locale: state.locale,
      functionLanguage: state.functionLanguage,
      decimalSeparator: state.decimalSeparator,
      functionRegistry: engine.getFormulaFunctionRegistry(),
    });
  };

  const getFormulaSignatureOptionState = () => {
    const state = _get();
    if (state.formulaRefAnchor) return null;
    if (state.editorSelectionStart !== state.editorSelectionEnd) return null;

    const help = getFormulaSignatureHelpResult();
    if (!help) return null;

    const activeIndex = resolveFormulaSignatureOptionIndex(
      state.editValue,
      help,
      state.formulaSignatureOptionIndex,
    );
    if (activeIndex === null || help.activeParameterIndex === null) return null;

    const options = help.signature.parameters[help.activeParameterIndex]?.options ?? [];
    if (options.length === 0) return null;

    return {
      help,
      options,
      activeIndex,
    };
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
      resetFormulaAssist();
      hideClipboardOverlay();
      return true;
    },
    applyFormulaSignatureOption: (value) => {
      const help = getFormulaSignatureHelpResult();
      if (!help || help.activeParameterIndex === null) return false;

      const activeParameter = help.signature.parameters[help.activeParameterIndex];
      if (!activeParameter?.options?.some((option) => option.value === value)) {
        return false;
      }

      const applied = applyFormulaSignatureOption(_get().editValue, help, value);
      session.setEditValue(applied.value);
      session.setEditorSelection(applied.cursor, applied.cursor);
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
    canCreateRangeFilter: () => {
      const { activeSheetId, selection } = session.getState();
      return canCreateRangeFilterFromSelection(
        engine.getSheet(activeSheetId),
        selection,
        engine.getState().config,
      );
    },
    createRangeFilterFromSelection: () => {
      const { activeSheetId, selection } = session.getState();
      const sheet = engine.getSheet(activeSheetId);
      const bounds = sheet ? getCreatableRangeFilterBounds(sheet, selection, engine.getState().config) : null;
      if (!sheet || !bounds) return false;

      const created = session.applyRangeFilter(bounds, {});
      if (created) {
        hideClipboardOverlay();
      }
      return created;
    },
    canFilterBySelectedCellValue: () => {
      const { activeSheetId, selection } = session.getState();
      const sheet = engine.getSheet(activeSheetId);
      if (!sheet) return false;
      return !!getSelectedCellFilterRequest(sheet, selection, engine.getState().config);
    },
    filterBySelectedCellValue: () => {
      const { activeSheetId, selection } = session.getState();
      const sheet = engine.getSheet(activeSheetId);
      if (!sheet) return false;
      const request = getSelectedCellFilterRequest(sheet, selection, engine.getState().config);
      if (!request) return false;

      const filtered = session.applyRangeFilter(request.bounds, {
        [request.col]: request.criterion,
      });
      if (filtered) {
        hideClipboardOverlay();
      }
      return filtered;
    },
    sortFilterRangeByColumn: (col, order) => {
      const { activeSheetId } = session.getState();
      const sheet = engine.getSheet(activeSheetId);
      if (!sheet?.filters) return false;

      const bounds = normalizeBounds(sheet.filters.range);
      if (col < bounds.topLeft.col || col > bounds.bottomRight.col) {
        return false;
      }

      const sorted = session.sortRangeByColumn(bounds, col, order);
      if (sorted) {
        hideClipboardOverlay();
      }
      return sorted;
    },
    sortFilterRangeByColor: (col, target, color) => {
      const { activeSheetId } = session.getState();
      const sheet = engine.getSheet(activeSheetId);
      if (!sheet?.filters) return false;

      const bounds = normalizeBounds(sheet.filters.range);
      if (col < bounds.topLeft.col || col > bounds.bottomRight.col) {
        return false;
      }

      const sorted = session.sortRangeByColor(bounds, col, target, color);
      if (sorted) {
        hideClipboardOverlay();
      }
      return sorted;
    },
    setFilterColumnCriterion: (col, criterion) => {
      const { activeSheetId } = session.getState();
      const sheet = engine.getSheet(activeSheetId);
      if (!sheet?.filters) return false;

      const bounds = normalizeBounds(sheet.filters.range);
      if (col < bounds.topLeft.col || col > bounds.bottomRight.col) {
        return false;
      }

      const updated = session.applyRangeFilter(bounds, {
        ...sheet.filters.criteria,
        [col]: criterion,
      });
      if (updated) {
        hideClipboardOverlay();
      }
      return updated;
    },
    clearFilterColumn: (col) => {
      const { activeSheetId } = session.getState();
      const sheet = engine.getSheet(activeSheetId);
      if (!sheet?.filters?.criteria[col]) return false;

      const bounds = normalizeBounds(sheet.filters.range);
      const nextCriteria = { ...sheet.filters.criteria };
      delete nextCriteria[col];

      const cleared = session.applyRangeFilter(bounds, nextCriteria);
      if (cleared) {
        hideClipboardOverlay();
      }
      return cleared;
    },
    canClearRangeFilters: () => {
      const sheet = engine.getSheet(session.getState().activeSheetId);
      return !!sheet?.filters || Object.keys(sheet?.filteredRows ?? {}).length > 0;
    },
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
