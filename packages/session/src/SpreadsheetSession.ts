import {
  cellValueToClipboardText,
  type SpreadsheetClipboard,
} from "./clipboard";
import {
  ClipboardSessionFacet,
  type SpreadsheetClipboardSessionApi,
} from "./clipboard-session";
import { getStableCellData } from "./cell-data";
import {
  createConditionalFormatEvaluationCache,
  getEffectiveCellData as resolveEffectiveCellData,
  type ConditionalFormatEvaluationCache,
  type ConditionalFormatEvaluationOptions,
} from "@msheet/conditional-formatting";
import { createSelection } from "@msheet/core/selection";
import type {
  BorderLineStyle,
  CellCoord,
  CellData,
  CellRange,
  CellValue,
  ConditionalFormatRule,
  SelectionRange,
  SelectionState,
  WorksheetFilterCriterion,
  WorksheetFilterTarget,
} from "@msheet/core/types";
import type {
  SpreadsheetDocumentState,
  SpreadsheetEngine,
  SpreadsheetSettings,
} from "@msheet/workbook";
import type { AutofillPlan } from "./autofill";
import {
  type HistoryEntry,
  type HistoryState,
  withHistory,
  withHistoryResult,
  undo as undoHistory,
  redo as redoHistory,
} from "./history";
import {
  type FormulaAutocompleteResult,
  type FormulaRef,
  type FormulaReferenceEditState,
  type FormulaSignatureHelpResult,
} from "@msheet/formula-language";
import {
  DEFAULT_BORDER_COLOR,
  DEFAULT_BORDER_LINE_STYLE,
  DEFAULT_BORDER_WIDTH,
} from "@msheet/core/borders";
import {
  expandBoundsToMergedRegions,
  getMergeBounds,
  type MergeSelectionMode,
} from "@msheet/core/merges";
import {
  normalizeBounds,
  type RectBounds,
} from "@msheet/core/bounds";
import {
  type FilterCellDisplayResolver,
  type FilterColumnValueType,
  type FilterHeaderColorOption,
  type FilterHeaderMenuModel,
  type FilterHeaderModel,
  type FilterHeaderOption,
  type FilterMenuConditionDraft,
  type FilterMenuConditionOperator,
  type FilterMenuConditionOperatorKey,
  type FilterMenuDraftInput,
  type FilterMenuDraftState,
} from "./filter-menu";
import {
  createCellDisplayResolver as createCellDisplayResolverForSettings,
  getCellDisplayTextAlign as getResolvedCellDisplayTextAlign,
  getCellDisplayTextColor as getResolvedCellDisplayTextColor,
  type CellDisplayResolver,
  type FormattedCellDisplay,
} from "./cell-display";
import {
  ConditionalFormatSessionFacet,
  type SpreadsheetConditionalFormatSessionApi,
  type SpreadsheetConditionalFormatPanelViewModel,
  type SpreadsheetConditionalFormatRulesMenuAvailability,
  type SpreadsheetConditionalFormatSelectionViewModel,
} from "./conditional-format-session";
import {
  SheetSessionFacet,
  type SheetSessionStatePatch,
  type SpreadsheetSheetsSessionApi,
  type SpreadsheetSheetTabsViewModel,
} from "./sheet-session";
import {
  ToolbarSessionFacet,
  type SpreadsheetToolbarActionsViewModel,
  type SpreadsheetToolbarFormattingModel,
  type SpreadsheetToolbarSettings,
  type SpreadsheetToolbarSessionApi,
} from "./toolbar-session";
import {
  ReferenceHighlightSessionFacet,
  type SpreadsheetReferenceHighlightSessionApi,
} from "./reference-highlight-session";
import {
  GoToSessionFacet,
  type SpreadsheetGoToDialogViewModel,
  type SpreadsheetGoToSessionApi,
} from "./go-to-session";
import {
  FindSessionFacet,
  type SpreadsheetFindSessionApi,
} from "./find-session";
import {
  EditorSessionFacet,
  type FormulaAssistModel,
  type FormulaAssistState,
  type FormulaRefTextSegment,
  type FormulaSignatureOptionState,
  type SpreadsheetEditorSessionApi,
} from "./editor-session";
import {
  FilterSessionFacet,
  type SpreadsheetFilterHeaderMenuSource,
  type SpreadsheetFilterSessionApi,
} from "./filter-session";
import {
  TableSessionFacet,
  type SpreadsheetTableSessionApi,
  type SpreadsheetTableTotalRowCommandModel,
} from "./table-session";
import {
  SelectionSessionFacet,
  type SpreadsheetSelectionSessionApi,
} from "./selection-session";
import {
  StructuralSessionFacet,
  type SpreadsheetStructuralSessionApi,
} from "./structural-session";
import {
  type GridContextMenuKind,
  type GridContextMenuModel,
} from "./grid-context-menu-model";
import {
  GridContextMenuSessionFacet,
  type SpreadsheetGridContextMenuSessionApi,
} from "./grid-context-menu-session";

export type {
  FormulaAutocompleteResult,
  FormulaRef,
  FormulaReferenceEditState,
  FormulaSignatureHelpResult,
};

export type {
  SpreadsheetClipboardCommand,
  SpreadsheetClipboardOverlayModel,
  SpreadsheetClipboardSessionApi,
} from "./clipboard-session";
export type {
  FormulaReferenceEditInput,
  FormulaReferenceEditOutput,
  SpreadsheetConditionalFormatSessionApi,
  SpreadsheetConditionalFormatPanelFormatSettings,
  SpreadsheetConditionalFormatPanelViewModel,
  SpreadsheetConditionalFormatRuleCommand,
  SpreadsheetConditionalFormatRulesMenuAvailability,
  SpreadsheetConditionalFormatSelectionViewModel,
} from "./conditional-format-session";
export type {
  SpreadsheetFindDialogCommand,
  SpreadsheetFindDialogCommandResult,
  SpreadsheetFindSessionApi,
  SpreadsheetFindSessionOptions,
  SpreadsheetReplaceAllResult,
  SpreadsheetReplaceResult,
  SpreadsheetReplaceSessionOptions,
} from "./find-session";
export type {
  SpreadsheetFilterHeaderMenuSource,
  SpreadsheetFilterSessionApi,
  SpreadsheetFilterSessionCommand,
  SpreadsheetToolbarFilterCommand,
} from "./filter-session";
export type {
  SpreadsheetCreateTableCommand,
  SpreadsheetCreateTableErrorCode,
  SpreadsheetCreateTableResult,
  SpreadsheetTableStructureCommand,
  SpreadsheetTableSessionApi,
  SpreadsheetTableTotalRowCommandModel,
  SpreadsheetToolbarTableCommand,
} from "./table-session";
export type {
  SpreadsheetStructuralCommand,
  SpreadsheetStructuralSessionApi,
} from "./structural-session";
export type {
  SpreadsheetGridContextMenuSessionApi,
} from "./grid-context-menu-session";
export type {
  SpreadsheetCallableGoToSessionApi,
  SpreadsheetGoToCommand,
  SpreadsheetGoToDialogViewModel,
  SpreadsheetGoToSessionApi,
  SpreadsheetGoToSpecialKind,
  SpreadsheetGoToSpecialOptions,
  SpreadsheetNameBoxCommand,
  SpreadsheetNameBoxCommitMode,
  SpreadsheetNameBoxCommitResult,
} from "./go-to-session";
export type {
  SpreadsheetReferenceHighlightCommand,
  SpreadsheetReferenceHighlightSessionApi,
  SpreadsheetReferenceHighlightSource,
} from "./reference-highlight-session";
export type {
  FormulaAssistKeyInput,
  FormulaAssistModel,
  FormulaAssistState,
  FormulaAutocompleteAssistModel,
  FormulaRefTextSegment,
  FormulaSignatureHelpAssistModel,
  FormulaSignatureOption,
  FormulaSignatureOptionState,
  SpreadsheetEditorCommand,
  SpreadsheetEditorCommandResult,
  SpreadsheetEditorSessionApi,
} from "./editor-session";
export type {
  Direction,
  SpreadsheetSelectionReadModel,
  SpreadsheetSelectionSessionApi,
} from "./selection-session";
export type {
  SpreadsheetSheetsSessionApi,
  SpreadsheetSheetTabCommand,
  SpreadsheetSheetTabsViewModel,
  SpreadsheetSheetTabViewModel,
} from "./sheet-session";
export type {
  SpreadsheetCustomColorCommand,
  SpreadsheetToolbarActionsViewModel,
  SpreadsheetToolbarBorderCommand,
  SpreadsheetToolbarBorderViewModel,
  SpreadsheetToolbarClearCommand,
  SpreadsheetToolbarClearCommandKind,
  SpreadsheetToolbarClearOption,
  SpreadsheetToolbarClearOptionId,
  SpreadsheetToolbarClearViewModel,
  SpreadsheetToolbarCommand,
  SpreadsheetToolbarCommandResult,
  SpreadsheetToolbarDisplayFormatShortcut,
  SpreadsheetToolbarDisplayFormatShortcutId,
  SpreadsheetToolbarFilterPrimary,
  SpreadsheetToolbarFilterPrimaryState,
  SpreadsheetToolbarFilterViewModel,
  SpreadsheetToolbarFormattingCommand,
  SpreadsheetToolbarFormattingModel,
  SpreadsheetToolbarFormattingViewModel,
  SpreadsheetToolbarFreezePaneCommand,
  SpreadsheetToolbarFreezePaneCommandKind,
  SpreadsheetToolbarFreezePaneOption,
  SpreadsheetToolbarFreezePaneOptionId,
  SpreadsheetToolbarFreezePaneViewModel,
  SpreadsheetToolbarHistoryClipboardCommand,
  SpreadsheetToolbarHistoryClipboardCommandResult,
  SpreadsheetToolbarHorizontalAlign,
  SpreadsheetToolbarHorizontalAlignOption,
  SpreadsheetToolbarMergeCommand,
  SpreadsheetToolbarMergeMenu,
  SpreadsheetToolbarMergeMenuState,
  SpreadsheetToolbarMergeOption,
  SpreadsheetToolbarMergePrimary,
  SpreadsheetToolbarMergePrimaryState,
  SpreadsheetToolbarMergeViewModel,
  SpreadsheetToolbarSettings,
  SpreadsheetToolbarSettingsCommand,
  SpreadsheetToolbarSettingsViewModel,
  SpreadsheetToolbarSessionApi,
  SpreadsheetToolbarTableStyleOption,
  SpreadsheetToolbarTableStyleOptionId,
  SpreadsheetToolbarTableStyleOptionsViewModel,
  SpreadsheetToolbarTableViewModel,
  SpreadsheetToolbarTextStyleKind,
  SpreadsheetToolbarTextStyleOption,
  SpreadsheetToolbarVerticalAlign,
  SpreadsheetToolbarVerticalAlignOption,
  SpreadsheetToolbarWrapStyleOption,
} from "./toolbar-session";

export type {
  FilterCellDisplayResolver,
  FilterColumnValueType,
  FilterHeaderColorOption,
  FilterHeaderMenuCommand,
  FilterHeaderMenuCommandModel,
  FilterHeaderMenuDraftModel,
  FilterHeaderMenuModel,
  FilterHeaderModel,
  FilterHeaderOption,
  FilterMenuConditionOperatorModel,
  FilterMenuConditionDraft,
  FilterMenuConditionOperator,
  FilterMenuConditionOperatorKey,
  FilterMenuConditionRelation,
  FilterMenuDraftInput,
  FilterMenuDraftState,
  FilterMenuMode,
} from "./filter-menu";

export type {
  GridContextMenuCommand,
  GridContextMenuCommandItem,
  GridContextMenuCommandItemKind,
  GridContextMenuItem,
  GridContextMenuKind,
  GridContextMenuModel,
  GridContextMenuPasteSpecialItem,
  GridContextMenuPasteSpecialModeItem,
  GridContextMenuSection,
  GridContextMenuSectionKind,
  GridContextMenuTableStructuralItem,
} from "./grid-context-menu-model";

export type { FilterHeaderColumnModel } from "./filter-menu";

export type { MergeSelectionMode };

export type SpreadsheetSessionDisplaySettings = Pick<
  SpreadsheetSettings,
  | "dateOrderPreference"
  | "decimalSeparator"
  | "functionLanguage"
  | "locale"
  | "thousandsSeparator"
>;

export interface SessionState {
  activeSheetId: string;
  selection: SelectionState;
  editingCell: CellCoord | null;
  editingSheetId: string | null;
  editValue: string;
  editCursorPos: number;
  formulaRefAnchor: CellCoord | null;
  formulaRefCurrent: CellCoord | null;
  formulaRefSheetId: string | null;
  formulaRefInsertPos: number;
  formulaRefLength: number;
  undoStack: HistoryEntry[];
  redoStack: HistoryEntry[];
  clipboard: SpreadsheetClipboard | null;
  clipboardMode: "copy" | "cut" | null;
  clipboardOverlayVisible: boolean;
  nextBorderColor: string;
  nextBorderWidth: number;
  nextBorderLineStyle: BorderLineStyle;
  editorSelectionStart: number;
  editorSelectionEnd: number;
  formulaAutocompleteIndex: number;
  formulaSignatureOptionIndex: number;
  recentGoToTargets: string[];
}

export interface CellReadOptions {
  sheetId?: string;
  resolveMergeAnchor?: boolean;
  context?: CellReadContext;
  conditionalFormatCache?: ConditionalFormatEvaluationCache;
}

export interface CellReadContext {
  readonly conditionalFormatCache: ConditionalFormatEvaluationCache;
  readonly conditionalFormatOptions: ConditionalFormatEvaluationOptions;
}

export interface CellMergeState {
  anchor: CellCoord;
  isAnchor: boolean;
  isCovered: boolean;
  rowSpan: number;
  colSpan: number;
}

export interface CellReadModel {
  coord: CellCoord;
  anchor: CellCoord;
  bounds: RectBounds;
  cell: CellData | undefined;
  isAnchor: boolean;
  isCovered: boolean;
  isMerged: boolean;
  isActive: boolean;
  isSelected: boolean;
  isEditing: boolean;
}

export type SessionListener = () => void;

interface SessionFacets {
  conditionalFormats: SpreadsheetConditionalFormatSessionApi;
  clipboard: SpreadsheetClipboardSessionApi;
  editor: SpreadsheetEditorSessionApi;
  filters: SpreadsheetFilterSessionApi;
  find: SpreadsheetFindSessionApi;
  goTo: SpreadsheetGoToSessionApi;
  gridContextMenu: SpreadsheetGridContextMenuSessionApi;
  referenceHighlights: SpreadsheetReferenceHighlightSessionApi;
  selection: SelectionSessionFacet;
  sheets: SpreadsheetSheetsSessionApi;
  structural: SpreadsheetStructuralSessionApi;
  tables: SpreadsheetTableSessionApi;
  toolbar: SpreadsheetToolbarSessionApi;
}

function areCellMergeStatesEqual(
  left: CellMergeState | undefined,
  right: CellMergeState,
): boolean {
  return !!left &&
    left.anchor.row === right.anchor.row &&
    left.anchor.col === right.anchor.col &&
    left.isAnchor === right.isAnchor &&
    left.isCovered === right.isCovered &&
    left.rowSpan === right.rowSpan &&
    left.colSpan === right.colSpan;
}

function isBoundsContainedInRange(bounds: RectBounds, range: SelectionRange | RectBounds): boolean {
  const target = normalizeBounds(bounds);
  const container = normalizeBounds(range);
  return (
    target.topLeft.row >= container.topLeft.row
    && target.bottomRight.row <= container.bottomRight.row
    && target.topLeft.col >= container.topLeft.col
    && target.bottomRight.col <= container.bottomRight.col
  );
}

function isBoundsInSelection(bounds: RectBounds, selection: SelectionState): boolean {
  return selection.ranges.some((range) => isBoundsContainedInRange(bounds, range));
}

/**
 * Headless interaction session layered on top of the document engine.
 * Tracks selection, editing state, clipboard state, and history.
 */
export class SpreadsheetSession {
  private state: SessionState;
  private listeners = new Set<SessionListener>();
  readonly conditionalFormats: SpreadsheetConditionalFormatSessionApi;
  readonly clipboard: SpreadsheetClipboardSessionApi;
  readonly editor: SpreadsheetEditorSessionApi;
  readonly filters: SpreadsheetFilterSessionApi;
  readonly find: SpreadsheetFindSessionApi;
  readonly goTo: SpreadsheetGoToSessionApi;
  readonly gridContextMenu: SpreadsheetGridContextMenuSessionApi;
  readonly referenceHighlights: SpreadsheetReferenceHighlightSessionApi;
  readonly selection: SpreadsheetSelectionSessionApi;
  private readonly selectionFacet: SelectionSessionFacet;
  readonly sheets: SpreadsheetSheetsSessionApi;
  readonly structural: SpreadsheetStructuralSessionApi;
  readonly tables: SpreadsheetTableSessionApi;
  readonly toolbar: SpreadsheetToolbarSessionApi;

  /**
   * Creates a session bound to a spreadsheet engine instance.
   */
  constructor(private readonly engine: SpreadsheetEngine) {
    const initialSheetId = this.engine.getState().sheetOrder[0];
    this.state = {
      activeSheetId: initialSheetId,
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
      clipboardOverlayVisible: false,
      nextBorderColor: DEFAULT_BORDER_COLOR,
      nextBorderWidth: DEFAULT_BORDER_WIDTH,
      nextBorderLineStyle: DEFAULT_BORDER_LINE_STYLE,
      editorSelectionStart: 0,
      editorSelectionEnd: 0,
      formulaAutocompleteIndex: -1,
      formulaSignatureOptionIndex: -1,
      recentGoToTargets: [],
    };
    const facets = this.createSessionFacets();
    this.conditionalFormats = facets.conditionalFormats;
    this.clipboard = facets.clipboard;
    this.editor = facets.editor;
    this.filters = facets.filters;
    this.find = facets.find;
    this.goTo = facets.goTo;
    this.gridContextMenu = facets.gridContextMenu;
    this.referenceHighlights = facets.referenceHighlights;
    this.selectionFacet = facets.selection;
    this.selection = facets.selection;
    this.sheets = facets.sheets;
    this.structural = facets.structural;
    this.tables = facets.tables;
    this.toolbar = facets.toolbar;

    this.engine.subscribe(() => this.syncWithEngine());
    this.syncWithEngine();
  }

  private createSessionFacets(): SessionFacets {
    const conditionalFormats = new ConditionalFormatSessionFacet({
      engine: this.engine,
      getFormatSettings: () => this.getToolbarSettings(),
      getFormulaArgumentSeparator: () => this.getFormulaArgumentSeparator(),
      getState: () => this.state,
      dismissClipboardOverlay: () => this.dismissClipboardOverlay(),
      withDocumentHistory: (action) => this.withDocumentHistory(action),
    });
    let selection: SelectionSessionFacet;
    let tables: TableSessionFacet;
    const clipboard = new ClipboardSessionFacet({
      engine: this.engine,
      buildSelectionState: (anchor, extent) => selection.internal.buildState(anchor, extent),
      getState: () => this.state,
      setSelectionFocus: (coord) => selection.internal.setFocus(coord),
      setState: (partial) => this.set(partial),
      withDocumentHistory: (action) => this.withDocumentHistory(action),
    });
    const editor = new EditorSessionFacet({
      buildSelectionState: (anchor, extent, sheetId) =>
        selection.internal.buildState(anchor, extent, sheetId),
      dismissClipboardOverlay: () => this.dismissClipboardOverlay(),
      engine: this.engine,
      getState: () => this.state,
      moveActiveCellBy: (dRow, dCol) => selection.internal.moveActiveCellBy(dRow, dCol),
      setSelectionFocus: (coord, sheetId) => selection.internal.setFocus(coord, sheetId),
      setState: (partial) => this.set(partial),
      tabWithinActiveTable: (backwards) => tables.internal.tabWithinActiveTable(backwards),
      withDocumentHistory: (action) => this.withDocumentHistory(action),
    });
    const filters = new FilterSessionFacet({
      engine: this.engine,
      dismissClipboardOverlay: () => this.dismissClipboardOverlay(),
      getState: () => this.state,
      notify: () => this.notify(),
      setState: (partial) => this.set(partial),
      withDocumentHistory: (action) => this.withDocumentHistory(action),
      withDocumentHistoryResult: (action, shouldRecord) =>
        this.withDocumentHistoryResult(action, shouldRecord),
    });
    const find = new FindSessionFacet({
      engine: this.engine,
      buildSelectionState: (anchor, extent, sheetId) =>
        selection.internal.buildState(anchor, extent, sheetId),
      dismissClipboardOverlay: () => this.dismissClipboardOverlay(),
      getState: () => this.state,
      setSelectionFocus: (coord, sheetId) => selection.internal.setFocus(coord, sheetId),
      setState: (partial) => this.set(partial),
      withDocumentHistory: (action) => this.withDocumentHistory(action),
      withDocumentHistoryResult: (action, shouldRecord) =>
        this.withDocumentHistoryResult(action, shouldRecord),
    });
    tables = new TableSessionFacet({
      engine: this.engine,
      buildSelectionState: (anchor, extent, sheetId) =>
        selection.internal.buildState(anchor, extent, sheetId),
      dismissClipboardOverlay: () => this.dismissClipboardOverlay(),
      getState: () => this.state,
      isFormulaMode: () => this.isFormulaMode(),
      resetEditingState: (sheetId) => this.resetEditingState(sheetId),
      setSelectionFocus: (coord, sheetId) => selection.internal.setFocus(coord, sheetId),
      setState: (partial) => this.set(partial),
      withDocumentHistory: (action) => this.withDocumentHistory(action),
      withDocumentHistoryResult: (action, shouldRecord) =>
        this.withDocumentHistoryResult(action, shouldRecord),
    });
    const referenceHighlights = new ReferenceHighlightSessionFacet({
      getConditionalFormatRangeHighlightRefs: (ranges) =>
        conditionalFormats.getRangeHighlightRefs(ranges),
      getConditionalFormulaHighlightRefs: (input) =>
        conditionalFormats.getFormulaHighlightRefs(input),
      getFormulaRefs: () => this.getFormulaRefs(),
      notify: () => this.notify(),
    });
    selection = new SelectionSessionFacet({
      engine: this.engine,
      commitEdit: () => editor.commitEdit(),
      dismissClipboardOverlay: () => this.dismissClipboardOverlay(),
      getState: () => this.state,
      isAtRefInsertPoint: () => this.isAtRefInsertPoint(),
      isFormulaMode: () => this.isFormulaMode(),
      moveFormulaRef: (dRow, dCol, extend) => editor.moveFormulaRef(dRow, dCol, extend),
      setState: (partial) => this.set(partial),
      startEditing: () => editor.startEditing(),
      tabWithinActiveTable: (shift) => tables.internal.tabWithinActiveTable(shift),
      withDocumentHistory: (action) => this.withDocumentHistory(action),
      withDocumentHistoryResult: (action, shouldRecord) =>
        this.withDocumentHistoryResult(action, shouldRecord),
    });
    const goTo = new GoToSessionFacet({
      engine: this.engine,
      buildSelectionRange: (anchor, extent, sheetId) =>
        selection.internal.buildRange(anchor, extent, sheetId),
      buildSelectionState: (anchor, extent, sheetId) =>
        selection.internal.buildState(anchor, extent, sheetId),
      dismissClipboardOverlay: () => this.dismissClipboardOverlay(),
      getSelectionNameBoxLabel: () => selection.getNameBoxLabel(),
      getState: () => this.state,
      setSelectionFocus: (coord, sheetId) => selection.internal.setFocus(coord, sheetId),
      setState: (partial) => this.set(partial),
      withDocumentHistory: (action) => this.withDocumentHistory(action),
      withDocumentHistoryResult: (action, shouldRecord) =>
        this.withDocumentHistoryResult(action, shouldRecord),
    });
    const sheets = new SheetSessionFacet({
      engine: this.engine,
      buildSelectionState: (anchor, extent, sheetId) =>
        selection.internal.buildState(anchor, extent, sheetId),
      dismissClipboardOverlay: () => this.dismissClipboardOverlay(),
      getDocumentState: () => this.engine.getState(),
      getState: () => this.state,
      isFormulaMode: () => this.isFormulaMode(),
      resetEditingState: (sheetId): SheetSessionStatePatch =>
        this.resetEditingState(sheetId),
      setSelectionFocus: (coord, sheetId) => selection.internal.setFocus(coord, sheetId),
      setState: (partial) => this.set(partial),
    });
    const structural = new StructuralSessionFacet({
      engine: this.engine,
      buildSelectionState: (anchor, extent) => selection.internal.buildState(anchor, extent),
      dismissClipboardOverlay: () => this.dismissClipboardOverlay(),
      getState: () => this.state,
      isFormulaMode: () => this.isFormulaMode(),
      setSelectionFocus: (coord) => selection.internal.setFocus(coord),
      setState: (partial) => this.set(partial),
      withDocumentHistory: (action) => this.withDocumentHistory(action),
    });
    const toolbar = new ToolbarSessionFacet({
      engine: this.engine,
      buildSelectionState: (anchor, extent) => selection.internal.buildState(anchor, extent),
      canClearRangeFilters: () => filters.canClearRangeFilters(),
      canCreateRangeFilter: () => filters.canCreateRangeFilter(),
      copy: () => clipboard.copy(),
      copySelectionAsTSV: () => clipboard.copySelectionAsTSV(),
      cut: () => clipboard.cut(),
      dismissClipboardOverlay: () => this.dismissClipboardOverlay(),
      dispatchFilterCommand: (command) => filters.dispatchToolbarCommand(command),
      dispatchTableCommand: (command) => tables.dispatchToolbarCommand(command),
      executeFilterCommand: (command) => filters.executeToolbarCommand(command),
      executeTableCommand: (command) => tables.executeToolbarCommand(command),
      getActiveTable: () => tables.getActiveTable(),
      getState: () => this.state,
      paste: () => clipboard.paste(),
      pasteSpecial: (mode) => clipboard.pasteSpecial(mode),
      pasteText: (text) => clipboard.pasteText(text),
      redo: () => this.redo(),
      setSelectionFocus: (coord) => selection.internal.setFocus(coord),
      setState: (partial) => this.set(partial),
      undo: () => this.undo(),
      withDocumentHistory: (action) => this.withDocumentHistory(action),
      withDocumentHistoryResult: (action, shouldRecord) =>
        this.withDocumentHistoryResult(action, shouldRecord),
    });
    const gridContextMenu = new GridContextMenuSessionFacet({
      engine: this.engine,
      clipboard,
      dismissClipboardOverlay: () => this.dismissClipboardOverlay(),
      filters,
      getState: () => this.state,
      structural,
      tables,
      toolbar,
    });

    return {
      conditionalFormats,
      clipboard,
      editor,
      filters,
      find,
      goTo,
      gridContextMenu,
      referenceHighlights,
      selection,
      sheets,
      structural,
      tables,
      toolbar,
    };
  }

  /**
   * Returns the current session state.
   */
  getState(): SessionState {
    return this.state;
  }

  /**
   * Returns the underlying document state from the engine.
   */
  getDocumentState(): SpreadsheetDocumentState {
    return this.engine.getState();
  }

  /**
   * Returns the configured grid dimensions for the workbook.
   */
  getGridSize(): { cols: number; rows: number } {
    const { cols, rows } = this.engine.getState().config;
    return { cols, rows };
  }

  /**
   * Returns spreadsheet display/formatting settings used by UI renderers.
   */
  getDisplaySettings(): SpreadsheetSessionDisplaySettings {
    const {
      dateOrderPreference,
      decimalSeparator,
      functionLanguage,
      locale,
      thousandsSeparator,
    } = this.engine.getSettings();

    return {
      dateOrderPreference,
      decimalSeparator,
      functionLanguage,
      locale,
      thousandsSeparator,
    };
  }

  /**
   * Returns spreadsheet settings used by app toolbar controls.
   */
  getToolbarSettings(): SpreadsheetToolbarSettings {
    return this.toolbar.getSettings();
  }

  /**
   * Returns the semantic toolbar action state for app chrome.
   */
  getToolbarActionsViewModel(): SpreadsheetToolbarActionsViewModel {
    return this.toolbar.getActionsModel();
  }

  /**
   * Returns the semantic toolbar formatting state for app chrome.
   */
  getToolbarFormattingViewModel(): SpreadsheetToolbarFormattingModel {
    return this.toolbar.getFormattingModel();
  }

  /**
   * Creates a display resolver using the current spreadsheet display settings.
   */
  createCellDisplayResolver(): CellDisplayResolver {
    const {
      dateOrderPreference,
      decimalSeparator,
      functionLanguage,
      locale,
      thousandsSeparator,
    } = this.getDisplaySettings();

    return createCellDisplayResolverForSettings(
      locale,
      dateOrderPreference,
      decimalSeparator,
      thousandsSeparator,
      functionLanguage,
    );
  }

  /**
   * Returns the semantic text alignment for a cell's displayed value.
   */
  getCellDisplayTextAlign(cell: CellData | undefined): "left" | "center" | "right" {
    return getResolvedCellDisplayTextAlign(cell);
  }

  /**
   * Returns the display text color, including value-derived colors such as errors.
   */
  getCellDisplayTextColor(
    cell: CellData | undefined,
    display?: FormattedCellDisplay,
  ): string {
    return getResolvedCellDisplayTextColor(cell, display, "");
  }

  /**
   * Returns the MIME type used for msheet rich clipboard payloads.
   */
  getClipboardMimeType(): string {
    return this.clipboard.getMimeType();
  }

  /**
   * Formats a cell value with the same plain-text rules used by clipboard export.
   */
  formatCellValueForClipboard(value: CellValue): string {
    return cellValueToClipboardText(value);
  }

  /**
   * Returns the active selection label used by the formula bar name box.
   */
  getSelectionLabel(): string {
    return this.selection.getLabel();
  }

  /**
   * Returns the name-box display label, preferring a named range that matches the selection.
   */
  getSelectionNameBoxLabel(): string {
    return this.selection.getNameBoxLabel();
  }

  /**
   * Returns the formula argument separator for the current spreadsheet dialect.
   */
  getFormulaArgumentSeparator(): string {
    return this.editor.getFormulaArgumentSeparator();
  }

  /**
   * Formats conditional-format apply ranges using the current spreadsheet address notation.
   */
  formatConditionalFormatRanges(
    ranges: Array<Pick<CellRange, "start" | "end">>,
    separator: string = this.getFormulaArgumentSeparator(),
  ): string {
    return this.conditionalFormats.formatRanges(ranges, separator);
  }

  /**
   * Parses conditional-format apply range text into selection ranges.
   */
  parseConditionalFormatRangeText(
    text: string,
    separator: string = this.getFormulaArgumentSeparator(),
  ): SelectionRange[] | null {
    return this.conditionalFormats.parseRangeText(text, separator);
  }

  /**
   * Returns whether any conditional-format rule intersects the provided ranges.
   */
  conditionalFormatRulesIntersectRanges(
    rules: ConditionalFormatRule[],
    ranges: SelectionRange[],
  ): boolean {
    return this.conditionalFormats.rulesIntersectRanges(rules, ranges);
  }

  /**
   * Returns the semantic conditional-format panel state for app chrome.
   */
  getConditionalFormatPanelViewModel(): SpreadsheetConditionalFormatPanelViewModel {
    return this.conditionalFormats.getPanelViewModel();
  }

  /**
   * Returns availability for conditional-format rule menu actions.
   */
  getConditionalFormatRulesMenuAvailability(
    ranges: SelectionRange[] = this.state.selection.ranges,
  ): SpreadsheetConditionalFormatRulesMenuAvailability {
    return this.conditionalFormats.getRulesMenuAvailability(ranges);
  }

  /**
   * Returns the active conditional-format selection read model.
   */
  getConditionalFormatSelectionViewModel(
    rangeSeparator: string = this.getFormulaArgumentSeparator(),
  ): SpreadsheetConditionalFormatSelectionViewModel {
    return this.conditionalFormats.getSelectionViewModel(rangeSeparator);
  }

  /**
   * Formats selected ranges as formula reference text for conditional-format formula inputs.
   */
  formatConditionalFormulaReferenceRanges(
    ranges: Array<Pick<CellRange, "start" | "end">>,
    refSheetId: string,
    separator: string = this.getFormulaArgumentSeparator(),
    editingSheetId: string | null = this.state.activeSheetId,
  ): string {
    return this.conditionalFormats.formatFormulaReferenceRanges(
      ranges,
      refSheetId,
      separator,
      editingSheetId,
    );
  }

  /**
   * Builds formula-reference highlight ranges for conditional-format apply range input.
   */
  getConditionalFormatRangeHighlightRefs(ranges: SelectionRange[] | null): FormulaRef[] {
    return this.conditionalFormats.getRangeHighlightRefs(ranges);
  }

  /**
   * Builds formula-reference highlight ranges for a conditional-format formula input.
   */
  getConditionalFormulaHighlightRefs(input: string): FormulaRef[] {
    return this.conditionalFormats.getFormulaHighlightRefs(input);
  }

  /**
   * Returns the currently active grid reference highlights.
   */
  getActiveReferenceHighlights(): FormulaRef[] {
    return this.referenceHighlights.getActiveHighlights();
  }

  /**
   * Returns whether a conditional-format operand is being edited as a formula.
   */
  isConditionalFormulaOperandInput(value: string): boolean {
    return this.conditionalFormats.isFormulaOperandInput(value);
  }

  /**
   * Normalizes a conditional-format formula input to canonical persisted form.
   */
  normalizeConditionalFormulaInputForUi(value: string): string | null {
    return this.conditionalFormats.normalizeFormulaInputForUi(value);
  }

  /**
   * Returns whether a conditional-format operand is a valid formula input.
   */
  isValidConditionalFormulaOperandInput(value: string): boolean {
    return this.conditionalFormats.isValidFormulaOperandInput(value);
  }

  /**
   * Localizes a canonical conditional-format formula for UI display.
   */
  localizeConditionalFormulaForUi(formula: string): string {
    return this.conditionalFormats.localizeFormulaForUi(formula);
  }

  /**
   * Returns the value shown in the formula bar for the current edit or active cell.
   */
  getFormulaBarDisplayValue(): string {
    return this.editor.getFormulaBarDisplayValue();
  }

  /**
   * Creates a reusable read context for batched cell reads.
   */
  createCellReadContext(): CellReadContext {
    const conditionalFormatCache = createConditionalFormatEvaluationCache();
    return {
      conditionalFormatCache,
      conditionalFormatOptions: this.getConditionalFormatEvaluationOptions(conditionalFormatCache),
    };
  }

  /**
   * Returns a defensive copy of the active cell coordinate.
   */
  getActiveCell(): CellCoord {
    return { ...this.selection.getActiveCell() };
  }

  /**
   * Returns the active cell coordinate formatted as an A1-style label.
   */
  getActiveCellLabel(): string {
    return this.selection.getActiveCellLabel();
  }

  /**
   * Returns the stored cell data at the active cell coordinate.
   */
  getActiveCellData(): CellData | undefined {
    return this.selection.getActiveCellData();
  }

  /**
   * Returns the stored cell data for an active-sheet coordinate.
   */
  getStoredCellData(
    row: number,
    col: number,
    sheetId: string = this.state.activeSheetId,
  ): CellData | undefined {
    return this.engine.getCellData(sheetId, row, col);
  }

  /**
   * Returns effective cell data after merge-anchor resolution and conditional formats.
   */
  getEffectiveCellData(
    row: number,
    col: number,
    options: CellReadOptions = {},
  ): CellData | undefined {
    const sheetId = options.sheetId ?? this.state.activeSheetId;
    const sheet = this.engine.getSheet(sheetId);
    const coord = options.resolveMergeAnchor === false
      ? { row, col }
      : this.getCellMergeState(row, col, sheetId).anchor;

    return resolveEffectiveCellData(
      sheet,
      coord,
      options.context?.conditionalFormatOptions
        ?? this.getConditionalFormatEvaluationOptions(options.conditionalFormatCache),
    );
  }

  /**
   * Returns a stable, defensive effective-cell copy for render selectors.
   */
  getStableEffectiveCellData(
    row: number,
    col: number,
    previous?: CellData,
    options: CellReadOptions = {},
  ): CellData | undefined {
    return getStableCellData(previous, this.getEffectiveCellData(row, col, options));
  }

  /**
   * Returns a merge-aware, session-aware read model for a cell coordinate.
   */
  getCellReadModel(
    row: number,
    col: number,
    options: CellReadOptions = {},
  ): CellReadModel {
    const sheetId = options.sheetId ?? this.state.activeSheetId;
    const mergeInfo = this.engine.getMergeInfo(sheetId, { row, col });
    const bounds = mergeInfo
      ? normalizeBounds(mergeInfo.region)
      : {
          topLeft: { row, col },
          bottomRight: { row, col },
        };
    const rowSpan = bounds.bottomRight.row - bounds.topLeft.row + 1;
    const colSpan = bounds.bottomRight.col - bounds.topLeft.col + 1;
    const mergeAnchor = mergeInfo?.anchor ?? { row, col };
    const anchor = options.resolveMergeAnchor === false
      ? { row, col }
      : mergeAnchor;
    const cell = this.getEffectiveCellData(anchor.row, anchor.col, {
      ...options,
      sheetId,
      resolveMergeAnchor: false,
    });
    const isActive =
      sheetId === this.state.activeSheetId &&
      this.state.selection.activeCell.row === anchor.row &&
      this.state.selection.activeCell.col === anchor.col;
    const isEditing =
      this.state.editingSheetId === sheetId &&
      this.state.editingCell?.row === anchor.row &&
      this.state.editingCell?.col === anchor.col;
    const isSelected =
      sheetId === this.state.activeSheetId &&
      isBoundsInSelection(bounds, this.state.selection);

    return {
      coord: { row, col },
      anchor,
      bounds,
      cell,
      isAnchor: mergeInfo?.isAnchor ?? true,
      isCovered: mergeInfo ? !mergeInfo.isAnchor : false,
      isMerged: rowSpan > 1 || colSpan > 1,
      isActive,
      isSelected,
      isEditing,
    };
  }

  /**
   * Returns non-covered cell read models for a bounds range, expanded for merges.
   */
  getCellReadModels(
    bounds: RectBounds,
    options: CellReadOptions = {},
  ): CellReadModel[] {
    const sheetId = options.sheetId ?? this.state.activeSheetId;
    const sheet = this.engine.getSheet(sheetId);
    if (!sheet) return [];

    const renderBounds = expandBoundsToMergedRegions(sheet, normalizeBounds(bounds));
    const cells: CellReadModel[] = [];

    for (let row = renderBounds.topLeft.row; row <= renderBounds.bottomRight.row; row += 1) {
      for (let col = renderBounds.topLeft.col; col <= renderBounds.bottomRight.col; col += 1) {
        const model = this.getCellReadModel(row, col, {
          ...options,
          sheetId,
          resolveMergeAnchor: true,
        });
        if (model.isCovered) continue;
        cells.push(model);
      }
    }

    return cells;
  }

  /**
   * Returns the normalized bounds spanning the current selection.
   */
  getSelectionBounds(): RectBounds {
    return this.selection.getBounds();
  }

  /**
   * Returns whether the active session selection has exactly one range.
   */
  hasSingleSelectionRange(): boolean {
    return this.selection.hasSingleRange();
  }

  /**
   * Returns whether a coordinate is the session active cell.
   */
  isActiveCell(row: number, col: number): boolean {
    return this.selection.isActiveCell(row, col);
  }

  /**
   * Returns the merge bounds for a coordinate, or the single-cell bounds when unmerged.
   */
  getCellMergeBounds(
    row: number,
    col: number,
    sheetId: string = this.state.activeSheetId,
  ): RectBounds {
    return getMergeBounds(this.engine.getSheet(sheetId), { row, col });
  }

  /**
   * Returns the render-facing merge state for a coordinate.
   */
  getCellMergeState(
    row: number,
    col: number,
    sheetId: string = this.state.activeSheetId,
  ): CellMergeState {
    const info = this.engine.getMergeInfo(sheetId, { row, col });
    if (!info) {
      return {
        anchor: { row, col },
        isAnchor: true,
        isCovered: false,
        rowSpan: 1,
        colSpan: 1,
      };
    }

    const bounds = normalizeBounds(info.region);
    return {
      anchor: { ...info.anchor },
      isAnchor: info.isAnchor,
      isCovered: !info.isAnchor,
      rowSpan: bounds.bottomRight.row - bounds.topLeft.row + 1,
      colSpan: bounds.bottomRight.col - bounds.topLeft.col + 1,
    };
  }

  /**
   * Returns a stable merge-state object when the merge geometry has not changed.
   */
  getStableCellMergeState(
    row: number,
    col: number,
    previous?: CellMergeState,
    sheetId: string = this.state.activeSheetId,
  ): CellMergeState {
    const next = this.getCellMergeState(row, col, sheetId);
    if (previous && areCellMergeStatesEqual(previous, next)) return previous;
    return next;
  }

  /**
   * Returns whether a coordinate's merge-aware bounds are inside the current selection.
   */
  isCellSelected(row: number, col: number): boolean {
    return this.selection.isCellSelected(row, col);
  }

  /**
   * Returns whether the current selection can be merged in the requested mode.
   */
  canMergeSelection(mode: MergeSelectionMode = "all"): boolean {
    return this.toolbar.canMergeSelection(mode);
  }

  /**
   * Returns whether the current single-range selection touches any merged region.
   */
  hasMergeInSelection(): boolean {
    return this.toolbar.hasMergeInSelection();
  }

  /**
   * Returns whether the current selection contains any explicit border edges.
   */
  hasBorderInSelection(): boolean {
    return this.toolbar.hasBorderInSelection();
  }

  /**
   * Builds an autofill preview plan from the current selection to a target cell.
   */
  getAutofillPlan(target: CellCoord): AutofillPlan | null {
    return this.selection.getAutofillPlan(target);
  }

  /**
   * Registers a listener that fires when session state changes.
   */
  subscribe(listener: SessionListener): () => void {
    this.listeners.add(listener);
    return () => this.listeners.delete(listener);
  }

  private notify(): void {
    for (const listener of this.listeners) listener();
  }

  private dismissClipboardOverlay(): void {
    this.clipboard.dismissOverlay();
  }

  private set(partial: Partial<SessionState>): void {
    const next = { ...this.state, ...partial };
    if (shallowEqualSessionState(next, this.state)) return;
    this.state = next;
    this.notify();
  }

  private getHistoryState(): HistoryState {
    return {
      undoStack: this.state.undoStack,
      redoStack: this.state.redoStack,
    };
  }

  private getConditionalFormatEvaluationOptions(
    cache?: ConditionalFormatEvaluationCache,
  ): ConditionalFormatEvaluationOptions {
    const document = this.engine.getState();
    const settings = this.engine.getSettings();
    return {
      sheets: document.sheets,
      sheetOrder: document.sheetOrder,
      namedRanges: document.namedRanges,
      locale: this.engine.getLocale(),
      dateOrderPreference: settings.dateOrderPreference,
      decimalSeparator: settings.decimalSeparator,
      thousandsSeparator: settings.thousandsSeparator,
      functionRegistry: this.engine.getFormulaFunctionRegistry(),
      ...(cache ? { cache } : {}),
    };
  }

  private setHistoryState(partial: Partial<HistoryState>): void {
    this.set(partial);
  }

  private withDocumentHistory(action: () => void): void {
    withHistory(
      () => this.engine.createDocumentSnapshot(),
      () => this.getHistoryState(),
      (history) => this.setHistoryState(history),
      action,
    );
  }

  private withDocumentHistoryResult<T>(
    action: () => T,
    shouldRecord?: (result: T) => boolean,
  ): T {
    return withHistoryResult(
      () => this.engine.createDocumentSnapshot(),
      () => this.getHistoryState(),
      (history) => this.setHistoryState(history),
      action,
      shouldRecord,
    );
  }

  private syncWithEngine(): void {
    const document = this.engine.getState();
    const nextActiveSheetId =
      document.sheets[this.state.activeSheetId]
        ? this.state.activeSheetId
        : document.sheetOrder[0];

    const editingSheetMissing =
      this.state.editingSheetId !== null &&
      !document.sheets[this.state.editingSheetId];

    if (editingSheetMissing) {
      this.selectionFacet.internal.setFocus({ row: 0, col: 0 }, nextActiveSheetId);
      this.set({
        activeSheetId: nextActiveSheetId,
        selection: this.selectionFacet.internal.buildState(
          { row: 0, col: 0 },
          { row: 0, col: 0 },
          nextActiveSheetId,
        ),
        editingCell: null,
        editingSheetId: null,
        editValue: "",
        editCursorPos: 0,
        formulaRefAnchor: null,
        formulaRefCurrent: null,
        formulaRefSheetId: null,
        formulaRefInsertPos: 0,
        formulaRefLength: 0,
        editorSelectionStart: 0,
        editorSelectionEnd: 0,
      });
      return;
    }

    if (nextActiveSheetId !== this.state.activeSheetId) {
      this.selectionFacet.internal.setFocus({ row: 0, col: 0 }, nextActiveSheetId);
      this.set({
        activeSheetId: nextActiveSheetId,
        selection: this.selectionFacet.internal.buildState(
          { row: 0, col: 0 },
          { row: 0, col: 0 },
          nextActiveSheetId,
        ),
      });
      return;
    }

    if (!this.state.editingCell) {
      const visibleActiveCell = this.selectionFacet.internal.setFocus(
        this.state.selection.activeCell,
        nextActiveSheetId,
      );
      const selectionChanged =
        visibleActiveCell.row !== this.state.selection.activeCell.row
        || visibleActiveCell.col !== this.state.selection.activeCell.col;
      if (
        selectionChanged ||
        this.state.editorSelectionStart !== 0 ||
        this.state.editorSelectionEnd !== 0
      ) {
        if (selectionChanged) {
          this.selectionFacet.internal.setFocus(visibleActiveCell, nextActiveSheetId);
        }
        this.set({
          ...(selectionChanged
            ? {
                selection: {
                  ...this.state.selection,
                  activeCell: visibleActiveCell,
                },
              }
            : {}),
          editorSelectionStart: 0,
          editorSelectionEnd: 0,
        });
      }
      return;
    }

    const length = this.state.editValue.length;
    let { editorSelectionStart, editorSelectionEnd, editCursorPos } = this.state;
    editorSelectionStart = Math.min(editorSelectionStart, length);
    editorSelectionEnd = Math.min(editorSelectionEnd, length);
    editCursorPos = Math.min(editCursorPos, length);

    if (editCursorPos !== editorSelectionEnd) {
      editorSelectionStart = editCursorPos;
      editorSelectionEnd = editCursorPos;
    }

    this.set({ editorSelectionStart, editorSelectionEnd, editCursorPos });
  }

  private resetFormulaAutocompleteState(): Pick<
    SessionState,
    "formulaAutocompleteIndex"
  > {
    return {
      formulaAutocompleteIndex: -1,
    };
  }

  private resetFormulaSignatureOptionState(): Pick<
    SessionState,
    "formulaSignatureOptionIndex"
  > {
    return {
      formulaSignatureOptionIndex: -1,
    };
  }

  private resetFormulaAssistState(): Pick<
    SessionState,
    "formulaAutocompleteIndex" | "formulaSignatureOptionIndex"
  > {
    return {
      ...this.resetFormulaAutocompleteState(),
      ...this.resetFormulaSignatureOptionState(),
    };
  }

  private resetFormulaRefState(): Pick<
    SessionState,
    | "formulaRefAnchor"
    | "formulaRefCurrent"
    | "formulaRefSheetId"
    | "formulaRefInsertPos"
    | "formulaRefLength"
  > {
    return {
      formulaRefAnchor: null,
      formulaRefCurrent: null,
      formulaRefSheetId: null,
      formulaRefInsertPos: 0,
      formulaRefLength: 0,
    };
  }

  private resetEditingState(activeSheetId: string): Partial<SessionState> {
    return {
      activeSheetId,
      editingCell: null,
      editingSheetId: null,
      editValue: "",
      editCursorPos: 0,
      ...this.resetFormulaRefState(),
      editorSelectionStart: 0,
      editorSelectionEnd: 0,
      ...this.resetFormulaAssistState(),
    };
  }

  /**
   * Returns whether the current edit value is being treated as a formula.
   */
  isFormulaMode(): boolean {
    return this.editor.isFormulaMode();
  }

  /**
   * Returns whether directional input should insert or extend a formula reference.
   */
  isAtRefInsertPoint(): boolean {
    return this.editor.isAtRefInsertPoint();
  }

  /**
   * Returns autocomplete suggestions for the current formula edit buffer.
   */
  getFormulaAutocompleteResult(): FormulaAutocompleteResult | null {
    return this.editor.getFormulaAutocompleteResult();
  }

  /**
   * Returns signature help for the function call at the current editor cursor.
   */
  getFormulaSignatureHelpResult(): FormulaSignatureHelpResult | null {
    return this.editor.getFormulaSignatureHelpResult();
  }

  resolveFormulaSignatureOptionIndex(
    help: FormulaSignatureHelpResult,
    preferredIndex: number = -1,
    input: string = this.state.editValue,
  ): number | null {
    return this.editor.resolveFormulaSignatureOptionIndex(help, preferredIndex, input);
  }

  getFormulaAssistState(): FormulaAssistState {
    return this.editor.getFormulaAssistState();
  }

  getFormulaAssistModel(): FormulaAssistModel {
    return this.editor.getFormulaAssistModel();
  }

  getFormulaSignatureOptionState(preferredIndex: number = -1): FormulaSignatureOptionState | null {
    return this.editor.getFormulaSignatureOptionState(preferredIndex);
  }

  /**
   * Extracts formula references from the current edit buffer for editor highlighting.
   */
  getFormulaRefs(): FormulaRef[] {
    return this.editor.getFormulaRefs();
  }

  getFormulaRefTextSegments(
    refs: readonly FormulaRef[] = this.getFormulaRefs(),
  ): FormulaRefTextSegment[] {
    return this.editor.getFormulaRefTextSegments(refs);
  }

  /**
   * Returns the Excel-style absolute reference used to prefill Create Table.
   */
  getCreateTableRangeLabel(): string {
    return this.tables.getCreateRangeLabel();
  }

  getTableTotalRowCommandModel(
    tableId: string,
    columnIndex: number,
  ): SpreadsheetTableTotalRowCommandModel {
    return this.tables.getTotalRowCommandModel(tableId, columnIndex);
  }

  canEditActiveTableRows(): boolean {
    return this.tables.canEditActiveRows();
  }

  canEditActiveTableColumns(): boolean {
    return this.tables.canEditActiveColumns();
  }

  /**
   * Returns recent Go To targets for the current edit session.
   */
  getRecentGoToTargets(): string[] {
    return this.goTo.getRecentTargets();
  }

  getGoToDialogViewModel(): SpreadsheetGoToDialogViewModel {
    return this.goTo.getDialogModel();
  }

  /**
   * Restores the previous document snapshot from session history.
   */
  undo(): void {
    undoHistory(
      () => this.getHistoryState(),
      (history) => this.setHistoryState(history),
      (document) => this.engine.replaceDocument(document),
    );
    this.dismissClipboardOverlay();
  }

  /**
   * Reapplies a document snapshot that was previously undone.
   */
  redo(): void {
    redoHistory(
      () => this.getHistoryState(),
      (history) => this.setHistoryState(history),
      (document) => this.engine.replaceDocument(document),
    );
    this.dismissClipboardOverlay();
  }

  getSheetTabsViewModel(): SpreadsheetSheetTabsViewModel {
    return this.sheets.getTabsModel();
  }

  getGridContextMenuModel(kind: GridContextMenuKind): GridContextMenuModel {
    return this.gridContextMenu.getModel(kind);
  }

  getActiveFilterHeaderMenuSource(): SpreadsheetFilterHeaderMenuSource | null {
    return this.filters.getActiveHeaderMenuSource();
  }

  getFilterHeaderModel(
    visibleColStart: number,
    visibleColEnd: number,
    resolveDisplayText?: FilterCellDisplayResolver,
  ): FilterHeaderModel | null {
    return this.filters.getHeaderModel(visibleColStart, visibleColEnd, resolveDisplayText);
  }

  getFilterHeaderModels(
    visibleColStart: number,
    visibleColEnd: number,
    resolveDisplayText?: FilterCellDisplayResolver,
  ): FilterHeaderModel[] {
    return this.filters.getHeaderModels(visibleColStart, visibleColEnd, resolveDisplayText);
  }

  getFilterHeaderMenuModel(
    col: number,
    resolveDisplayText?: FilterCellDisplayResolver,
    blanksLabel = "Blanks",
  ): FilterHeaderMenuModel | null {
    return this.filters.getHeaderMenuModel(col, resolveDisplayText, blanksLabel);
  }

  getFilterTargetHeaderMenuModel(
    target: WorksheetFilterTarget,
    col: number,
    resolveDisplayText?: FilterCellDisplayResolver,
    blanksLabel = "Blanks",
  ): FilterHeaderMenuModel | null {
    return this.filters.getTargetHeaderMenuModel(target, col, resolveDisplayText, blanksLabel);
  }

  getFilterConditionOperators(
    columnValueType: FilterColumnValueType,
  ): FilterMenuConditionOperator[] {
    return this.filters.getConditionOperators(columnValueType);
  }

  filterConditionOperatorNeedsValue(operator: FilterMenuConditionOperatorKey): boolean {
    return this.filters.filterConditionOperatorNeedsValue(operator);
  }

  getDefaultFilterConditionValueOperator(
    columnValueType: FilterColumnValueType,
  ): FilterMenuConditionOperator {
    return this.filters.getDefaultConditionValueOperator(columnValueType);
  }

  getDefaultFilterMenuSelectedKeys(options: FilterHeaderOption[]): Set<string> {
    return this.filters.getDefaultMenuSelectedKeys(options);
  }

  getInitialFilterMenuDraftState(
    options: FilterHeaderOption[],
    filterColorOptions: FilterHeaderColorOption[],
    columnValueType: FilterColumnValueType,
    activeCriterion?: WorksheetFilterCriterion,
  ): FilterMenuDraftState {
    return this.filters.getInitialMenuDraftState(
      options,
      filterColorOptions,
      columnValueType,
      activeCriterion,
    );
  }

  isFilterConditionReady(draft: FilterMenuConditionDraft): boolean {
    return this.filters.isConditionReady(draft);
  }

  buildFilterMenuCriterion(
    draft: FilterMenuDraftInput,
    options: FilterHeaderOption[],
    filterColorOptions: FilterHeaderColorOption[],
    columnValueType: FilterColumnValueType,
  ): WorksheetFilterCriterion | null | undefined {
    return this.filters.buildMenuCriterion(
      draft,
      options,
      filterColorOptions,
      columnValueType,
    );
  }

  areFilterCriteriaEqual(
    left: WorksheetFilterCriterion | null | undefined,
    right: WorksheetFilterCriterion | null | undefined,
  ): boolean {
    return this.filters.areCriteriaEqual(left, right);
  }

  canCreateRangeFilter(): boolean {
    return this.filters.canCreateRangeFilter();
  }

  canFilterBySelectedCellValue(): boolean {
    return this.filters.canFilterBySelectedCellValue();
  }

  canClearRangeFilters(): boolean {
    return this.filters.canClearRangeFilters();
  }

  /**
   * Returns the active worksheet.
   */
  getActiveSheet() {
    return this.engine.getSheet(this.state.activeSheetId)!;
  }

  /**
   * Returns the stored cell data for a coordinate, if present.
   */
  getCellData(sheetId: string, row: number, col: number) {
    return this.engine.getCellData(sheetId, row, col);
  }
}

function shallowEqualSessionState(a: SessionState, b: SessionState): boolean {
  return (
    a.activeSheetId === b.activeSheetId &&
    a.selection === b.selection &&
    a.editingCell === b.editingCell &&
    a.editingSheetId === b.editingSheetId &&
    a.editValue === b.editValue &&
    a.editCursorPos === b.editCursorPos &&
    a.formulaRefAnchor === b.formulaRefAnchor &&
    a.formulaRefCurrent === b.formulaRefCurrent &&
    a.formulaRefSheetId === b.formulaRefSheetId &&
    a.formulaRefInsertPos === b.formulaRefInsertPos &&
    a.formulaRefLength === b.formulaRefLength &&
    a.undoStack === b.undoStack &&
    a.redoStack === b.redoStack &&
    a.clipboard === b.clipboard &&
    a.clipboardMode === b.clipboardMode &&
    a.clipboardOverlayVisible === b.clipboardOverlayVisible &&
    a.nextBorderColor === b.nextBorderColor &&
    a.nextBorderWidth === b.nextBorderWidth &&
    a.nextBorderLineStyle === b.nextBorderLineStyle &&
    a.editorSelectionStart === b.editorSelectionStart &&
    a.editorSelectionEnd === b.editorSelectionEnd &&
    a.formulaAutocompleteIndex === b.formulaAutocompleteIndex &&
    a.formulaSignatureOptionIndex === b.formulaSignatureOptionIndex &&
    a.recentGoToTargets === b.recentGoToTargets
  );
}
