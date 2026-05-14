import type {
  BorderLineStyle,
  BorderPreset,
  CellCoord,
  CellData,
  CellFormat,
  ConditionalFormatCondition,
  FilterCellDisplayResolver,
  FilterColumnValueType,
  FilterHeaderColorOption,
  FilterHeaderMenuModel,
  FilterHeaderModel,
  FilterHeaderOption,
  FilterMenuConditionDraft,
  FilterMenuConditionOperator,
  FilterMenuConditionOperatorKey,
  FilterMenuDraftInput,
  FilterMenuDraftState,
  FormulaRef,
  NamedRange,
  RectBounds,
  SelectionRange,
  SelectionState,
  SessionState,
  SpreadsheetClipboardInsertShift,
  SpreadsheetClipboardPayload,
  SpreadsheetCreateTableResult,
  SpreadsheetFindMatch,
  SpreadsheetFindNextResult,
  SpreadsheetFindSessionOptions,
  SpreadsheetReplaceAllResult,
  SpreadsheetReplaceResult,
  SpreadsheetReplaceSessionOptions,
  SpreadsheetGoToResult,
  SpreadsheetGoToSpecialKind,
  SpreadsheetGoToSpecialOptions,
  SpreadsheetPasteSpecialMode,
  SpreadsheetTable,
  SpreadsheetTableRemoveDuplicatesResult,
  SpreadsheetTableSortKey,
  SpreadsheetTableSortResult,
  SpreadsheetTableStyleOptions,
  SpreadsheetTableTotalFunction,
  Worksheet,
  WorksheetColorTarget,
  WorksheetFilterCriterion,
  WorksheetFilterTarget,
} from "@msheet/session";
import type {
  EditorSurface,
  KeyboardTarget,
  KeyInput,
  PointerMode,
  SpreadsheetRuntimeOptions,
  SpreadsheetRuntimeSnapshot,
  SpreadsheetSettings,
} from "./spreadsheet-runtime";
import type { DisplayLanguageSetting } from "../ui/display-language";

// Store interface — thin facade over the headless engine/session APIs.
export interface SpreadsheetStore {
  // Data
  sheets: Record<string, Worksheet>;
  sheetOrder: string[];
  namedRanges: Record<string, NamedRange>;
  tables: Record<string, SpreadsheetTable>;
  activeSheetId: string;
  config: { rows: number; cols: number };
  locale: string;
  functionLanguage: SpreadsheetSettings["functionLanguage"];
  displayLanguage: DisplayLanguageSetting;
  dateOrderPreference: SpreadsheetSettings["dateOrderPreference"];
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
  clipboardOverlayVisible: SessionState["clipboardOverlayVisible"];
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
  formulaReady: boolean;
  conditionalFormatInputRefs: FormulaRef[];
  recentGoToTargets: string[];

  // Cell actions
  setCellInput: (row: number, col: number, input: string) => void;
  setDateOrderPreference: (value: SpreadsheetSettings["dateOrderPreference"]) => void;
  setSettings: (settings: Partial<SpreadsheetSettings>) => void;
  setDisplayLanguage: (value: DisplayLanguageSetting) => void;
  rememberCustomColor: (color: string) => void;
  defineNamedRange: (name: string) => boolean;
  selectNamedRange: (name: string) => boolean;
  createTableFromReference: (reference: string, hasHeaders: boolean) => SpreadsheetCreateTableResult;
  resizeTable: (tableIdOrName: string, bounds: RectBounds) => SpreadsheetTable | null;
  setTableTotalRow: (tableIdOrName: string, showTotals: boolean) => SpreadsheetTable | null;
  setTableColumnTotal: (
    tableIdOrName: string,
    columnIdOrIndex: string | number,
    totalFunction: SpreadsheetTableTotalFunction,
  ) => SpreadsheetTable | null;
  setTableStyleOptions: (
    tableIdOrName: string,
    options: Partial<SpreadsheetTableStyleOptions>,
  ) => SpreadsheetTable | null;
  renameTable: (tableIdOrName: string, name: string) => boolean;
  removeTable: (tableIdOrName: string) => boolean;
  removeTableDuplicates: (
    tableIdOrName: string,
    columnIndexes: readonly number[],
  ) => SpreadsheetTableRemoveDuplicatesResult | null;
  sortTableByColumns: (
    tableIdOrName: string,
    sortKeys: readonly SpreadsheetTableSortKey[],
  ) => SpreadsheetTableSortResult | null;
  canEditActiveTableRows: () => boolean;
  canEditActiveTableColumns: () => boolean;
  goTo: (target: string) => SpreadsheetGoToResult;
  goToSpecial: (
    kind: SpreadsheetGoToSpecialKind,
    options?: SpreadsheetGoToSpecialOptions,
  ) => SpreadsheetGoToResult;
  findAll: (options: SpreadsheetFindSessionOptions) => SpreadsheetFindMatch[];
  findNext: (options: SpreadsheetFindSessionOptions) => SpreadsheetFindNextResult;
  replaceMatch: (
    match: SpreadsheetFindMatch,
    options: SpreadsheetReplaceSessionOptions,
  ) => SpreadsheetReplaceResult;
  replaceNext: (options: SpreadsheetReplaceSessionOptions) => SpreadsheetReplaceResult;
  replaceAll: (options: SpreadsheetReplaceSessionOptions) => SpreadsheetReplaceAllResult;
  selectFindMatch: (match: SpreadsheetFindMatch) => boolean;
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
  getCreateTableRangeLabel: () => string;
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
  freezeTopRow: () => boolean;
  freezeFirstColumn: () => boolean;
  freezePanesAtActiveCell: () => boolean;
  unfreezePanes: () => boolean;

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
  getFilterHeaderModels: (
    visibleColStart: number,
    visibleColEnd: number,
    resolveDisplayText: FilterCellDisplayResolver,
  ) => FilterHeaderModel[];
  getFilterHeaderMenuModel: (
    target: WorksheetFilterTarget,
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
  sortFilterTargetByColumn: (
    target: WorksheetFilterTarget,
    col: number,
    order: "asc" | "desc",
  ) => boolean;
  sortFilterTargetByColor: (
    filterTarget: WorksheetFilterTarget,
    col: number,
    target: WorksheetColorTarget,
    color?: string,
  ) => boolean;
  setFilterColumnCriterion: (col: number, criterion: WorksheetFilterCriterion) => boolean;
  setFilterTargetColumnCriterion: (
    target: WorksheetFilterTarget,
    col: number,
    criterion: WorksheetFilterCriterion,
  ) => boolean;
  clearFilterColumn: (col: number) => boolean;
  clearFilterTargetColumn: (target: WorksheetFilterTarget, col: number) => boolean;
  canClearRangeFilters: () => boolean;
  clearRangeFilters: () => boolean;
  clearFilterTarget: (target: WorksheetFilterTarget) => boolean;
  insertRowsAbove: () => void;
  insertRowsBelow: () => void;
  deleteRows: () => void;
  insertTableRowsAbove: () => void;
  insertTableRowsBelow: () => void;
  deleteTableRows: () => void;
  insertTableColumnsLeft: () => void;
  insertTableColumnsRight: () => void;
  deleteTableColumns: () => void;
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
  insertClipboardCells: (shift?: SpreadsheetClipboardInsertShift) => void;
  pasteSpecial: (mode: SpreadsheetPasteSpecialMode) => void;

  // History actions
  undo: () => void;
  redo: () => void;

  // Helpers
  getActiveSheet: () => Worksheet;
  getCellData: (sheetId: string, row: number, col: number) => CellData | undefined;
}

export type SpreadsheetStoreSnapshot = SpreadsheetRuntimeSnapshot & Pick<SpreadsheetStore, "displayLanguage">;

export type SpreadsheetStoreRuntimeOptions = Partial<SpreadsheetRuntimeOptions> & {
  displayLanguage?: DisplayLanguageSetting;
};
