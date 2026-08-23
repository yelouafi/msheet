import type { SpreadsheetClipboard } from "./clipboard";
import {
  ClipboardSessionFacet,
  type SpreadsheetClipboardSessionApi,
} from "./clipboard-session";
import { createSelection } from "@msheet/core/selection";
import type {
  BorderLineStyle,
  CellCoord,
  SelectionRange,
  SelectionState,
} from "@msheet/core/types";
import type {
  DataValidationMessageCode,
  DataValidationSourceError,
  SpreadsheetEngine,
  WorkbookHistoryCheckpoint,
  WorkbookMutationEffect,
  WorkbookDocument,
} from "@msheet/workbook";
import { getWorkbookMutationHistoryScope } from "@msheet/workbook";
import {
  type HistoryEntry,
  type HistoryState,
  withHistory,
  withCellHistoryResult,
  withCellRangeHistoryResult,
  withHistoryResult,
  withHistoryResultAsync,
  undo as undoHistory,
  redo as redoHistory,
} from "./history";
import {
  synchronousTextPasteCommitScheduler,
  synchronousTextPastePreparationExecutor,
  type TextPasteCommitScheduler,
  type TextPastePreparationExecutor,
} from "./text-paste";
import {
  DEFAULT_BORDER_COLOR,
  DEFAULT_BORDER_LINE_STYLE,
  DEFAULT_BORDER_WIDTH,
} from "@msheet/core/borders";
import {
  ConditionalFormatSessionFacet,
  type SpreadsheetConditionalFormatSessionApi,
} from "./conditional-format-session";
import {
  SheetSessionFacet,
  type SheetSessionStatePatch,
  type SpreadsheetSheetsSessionApi,
} from "./sheet-session";
import {
  ToolbarSessionFacet,
  type SpreadsheetToolbarSessionApi,
} from "./toolbar-session";
import {
  ReferenceHighlightSessionFacet,
  type SpreadsheetReferenceHighlightSessionApi,
} from "./reference-highlight-session";
import {
  GoToSessionFacet,
  type SpreadsheetGoToSessionApi,
} from "./go-to-session";
import {
  NamedRangeSessionFacet,
  type SpreadsheetNamedRangeSessionApi,
} from "./named-range-session";
import {
  FindSessionFacet,
  type SpreadsheetFindSessionApi,
} from "./find-session";
import {
  EditorSessionFacet,
  type SpreadsheetEditorSessionApi,
} from "./editor-session";
import {
  FilterSessionFacet,
  type SpreadsheetFilterSessionApi,
} from "./filter-session";
import {
  TableSessionFacet,
  type SpreadsheetTableSessionApi,
} from "./table-session";
import {
  SheetObjectSessionFacet,
  type SpreadsheetSheetObjectSessionApi,
} from "./sheet-object-session";
import {
  SelectionSessionFacet,
  type SpreadsheetSelectionSessionApi,
} from "./selection-session";
import {
  StructuralSessionFacet,
  type SpreadsheetStructuralSessionApi,
} from "./structural-session";
import {
  GridContextMenuSessionFacet,
  type SpreadsheetGridContextMenuSessionApi,
} from "./grid-context-menu-session";
import {
  GridReadSessionFacet,
  type SpreadsheetGridReadSessionApi,
} from "./grid-read-session";
import {
  DelimitedTextSessionFacet,
  type SpreadsheetDelimitedTextSessionApi,
} from "./delimited-text-session";
import {
  PivotTableSessionFacet,
  type SpreadsheetPivotTableSessionApi,
} from "./pivot-table-session";
import { PivotTableCommandQueue } from "./pivot-table-command-queue";
import {
  StatusBarSessionFacet,
  type SpreadsheetStatusBarSessionApi,
} from "./status-bar-session";
import {
  PrintSessionFacet,
  type SpreadsheetPrintScope,
  type SpreadsheetPrintSessionApi,
} from "./print-session";
import {
  DataValidationSessionFacet,
  type SpreadsheetDataValidationSessionApi,
  type SpreadsheetDataValidationFeedbackReadModel,
} from "./data-validation-session";
import {
  FormulaSuggestionSessionFacet,
  type SpreadsheetFormulaSuggestionSessionApi,
} from "./formula-suggestion-session";
import {
  FillSessionFacet,
  type SpreadsheetFillSessionApi,
} from "./fill-session";
import {
  FormatPainterSessionFacet,
  type SpreadsheetFormatPainterSessionApi,
} from "./format-painter-session";
import {
  TextToColumnsSessionFacet,
  type SpreadsheetTextToColumnsSessionApi,
} from "./text-to-columns-session";
import {
  RemoveDuplicatesSessionFacet,
  type SpreadsheetRemoveDuplicatesSessionApi,
} from "./remove-duplicates-session";
import {
  TrimWhitespaceSessionFacet,
  type SpreadsheetTrimWhitespaceSessionApi,
} from "./trim-whitespace-session";
import {
  HyperlinkSessionFacet,
  type SpreadsheetHyperlinkSessionApi,
} from "./hyperlink-session";

export interface SessionState {
  activeSheetId: string;
  selection: SelectionState;
  editingCell: CellCoord | null;
  editingSheetId: string | null;
  editValue: string;
  editValidationError: string | null;
  editValidationMessageCode: DataValidationMessageCode | null;
  editValidationSourceError: DataValidationSourceError | null;
  dataValidationFeedback: SpreadsheetDataValidationFeedbackReadModel | null;
  editCursorPos: number;
  formulaRefAnchor: CellCoord | null;
  formulaRefCurrent: CellCoord | null;
  formulaRefSheetId: string | null;
  formulaRefInsertPos: number;
  formulaRefLength: number;
  undoStack: HistoryEntry[];
  redoStack: HistoryEntry[];
  historyHeadVersion: number;
  clipboard: SpreadsheetClipboard | null;
  clipboardMode: "copy" | "cut" | null;
  clipboardOverlayVisible: boolean;
  formatPainter: SpreadsheetClipboard | null;
  nextBorderColor: string;
  nextBorderWidth: number;
  nextBorderLineStyle: BorderLineStyle;
  editorSelectionStart: number;
  editorSelectionEnd: number;
  formulaAutocompleteIndex: number;
  formulaSignatureOptionIndex: number;
  recentGoToTargets: string[];
  selectedSheetObjectId: string | null;
  printScope: SpreadsheetPrintScope;
}

export type SessionListener = () => void;

interface SessionFacets {
  conditionalFormats: SpreadsheetConditionalFormatSessionApi;
  clipboard: SpreadsheetClipboardSessionApi;
  dataValidation: SpreadsheetDataValidationSessionApi;
  delimitedText: SpreadsheetDelimitedTextSessionApi;
  editor: SpreadsheetEditorSessionApi;
  filters: SpreadsheetFilterSessionApi;
  fill: SpreadsheetFillSessionApi;
  find: SpreadsheetFindSessionApi;
  formatPainter: SpreadsheetFormatPainterSessionApi;
  formulaSuggestions: SpreadsheetFormulaSuggestionSessionApi;
  goTo: SpreadsheetGoToSessionApi;
  hyperlinks: SpreadsheetHyperlinkSessionApi;
  namedRanges: SpreadsheetNamedRangeSessionApi;
  grid: SpreadsheetGridReadSessionApi;
  gridContextMenu: SpreadsheetGridContextMenuSessionApi;
  pivotTables: SpreadsheetPivotTableSessionApi;
  printing: SpreadsheetPrintSessionApi;
  referenceHighlights: SpreadsheetReferenceHighlightSessionApi;
  removeDuplicates: SpreadsheetRemoveDuplicatesSessionApi;
  selection: SelectionSessionFacet;
  sheetObjects: SpreadsheetSheetObjectSessionApi;
  sheets: SpreadsheetSheetsSessionApi;
  statusBar: SpreadsheetStatusBarSessionApi;
  structural: SpreadsheetStructuralSessionApi;
  tables: SpreadsheetTableSessionApi;
  textToColumns: SpreadsheetTextToColumnsSessionApi;
  trimWhitespace: SpreadsheetTrimWhitespaceSessionApi;
  toolbar: SpreadsheetToolbarSessionApi;
}

export interface SpreadsheetSessionOptions {
  /**
   * Reports subscriber failures without aborting a committed session command.
   * Every subscriber is still invoked. The default reporter writes the error
   * to `console.error`.
   */
  onListenerError?: (error: unknown) => void;
  textPasteCommitScheduler?: TextPasteCommitScheduler;
  textPastePreparationExecutor?: TextPastePreparationExecutor;
}

/**
 * Headless interaction session layered on top of the document engine.
 * Tracks selection, editing state, clipboard state, and history.
 */
export class SpreadsheetSession {
  private state: SessionState;
  private listeners = new Set<SessionListener>();
  private asyncDocumentHistoryDepth = 0;
  private asyncHistoryHeadSnapshot: WorkbookHistoryCheckpoint | undefined;
  private readonly onListenerError: (error: unknown) => void;
  private readonly textPasteCommitScheduler: TextPasteCommitScheduler;
  private readonly textPastePreparationExecutor: TextPastePreparationExecutor;
  readonly conditionalFormats: SpreadsheetConditionalFormatSessionApi;
  readonly clipboard: SpreadsheetClipboardSessionApi;
  readonly dataValidation: SpreadsheetDataValidationSessionApi;
  readonly delimitedText: SpreadsheetDelimitedTextSessionApi;
  readonly editor: SpreadsheetEditorSessionApi;
  readonly filters: SpreadsheetFilterSessionApi;
  readonly fill: SpreadsheetFillSessionApi;
  readonly find: SpreadsheetFindSessionApi;
  readonly formatPainter: SpreadsheetFormatPainterSessionApi;
  readonly formulaSuggestions: SpreadsheetFormulaSuggestionSessionApi;
  readonly goTo: SpreadsheetGoToSessionApi;
  readonly hyperlinks: SpreadsheetHyperlinkSessionApi;
  readonly namedRanges: SpreadsheetNamedRangeSessionApi;
  readonly grid: SpreadsheetGridReadSessionApi;
  readonly gridContextMenu: SpreadsheetGridContextMenuSessionApi;
  readonly pivotTables: SpreadsheetPivotTableSessionApi;
  readonly printing: SpreadsheetPrintSessionApi;
  readonly referenceHighlights: SpreadsheetReferenceHighlightSessionApi;
  readonly removeDuplicates: SpreadsheetRemoveDuplicatesSessionApi;
  readonly selection: SpreadsheetSelectionSessionApi;
  private readonly selectionFacet: SelectionSessionFacet;
  readonly sheetObjects: SpreadsheetSheetObjectSessionApi;
  readonly sheets: SpreadsheetSheetsSessionApi;
  readonly statusBar: SpreadsheetStatusBarSessionApi;
  readonly structural: SpreadsheetStructuralSessionApi;
  readonly tables: SpreadsheetTableSessionApi;
  readonly textToColumns: SpreadsheetTextToColumnsSessionApi;
  readonly trimWhitespace: SpreadsheetTrimWhitespaceSessionApi;
  readonly toolbar: SpreadsheetToolbarSessionApi;

  /**
   * Creates a session bound to a spreadsheet engine instance.
   */
  constructor(
    private readonly engine: SpreadsheetEngine,
    options: SpreadsheetSessionOptions = {},
  ) {
    this.onListenerError = options.onListenerError ?? ((error) => {
      console.error("Spreadsheet session subscriber failed.", error);
    });
    this.textPasteCommitScheduler = options.textPasteCommitScheduler
      ?? synchronousTextPasteCommitScheduler;
    this.textPastePreparationExecutor = options.textPastePreparationExecutor
      ?? synchronousTextPastePreparationExecutor;
    const initialDocument = this.engine.getState();
    const initialSheetId = initialDocument.sheetOrder.find(
      (sheetId) => initialDocument.sheets[sheetId]?.visibility !== "hidden",
    ) ?? initialDocument.sheetOrder[0];
    this.state = {
      activeSheetId: initialSheetId,
      selection: createSelection({ row: 0, col: 0 }),
      editingCell: null,
      editingSheetId: null,
      editValue: "",
      editValidationError: null,
      editValidationMessageCode: null,
      editValidationSourceError: null,
      dataValidationFeedback: null,
      editCursorPos: 0,
      formulaRefAnchor: null,
      formulaRefCurrent: null,
      formulaRefSheetId: null,
      formulaRefInsertPos: 0,
      formulaRefLength: 0,
      undoStack: [],
      redoStack: [],
      historyHeadVersion: 0,
      clipboard: null,
      clipboardMode: null,
      clipboardOverlayVisible: false,
      formatPainter: null,
      nextBorderColor: DEFAULT_BORDER_COLOR,
      nextBorderWidth: DEFAULT_BORDER_WIDTH,
      nextBorderLineStyle: DEFAULT_BORDER_LINE_STYLE,
      editorSelectionStart: 0,
      editorSelectionEnd: 0,
      formulaAutocompleteIndex: -1,
      formulaSignatureOptionIndex: -1,
      recentGoToTargets: [],
      selectedSheetObjectId: null,
      printScope: "active-sheet",
    };
    const facets = this.createSessionFacets();
    this.conditionalFormats = facets.conditionalFormats;
    this.clipboard = facets.clipboard;
    this.dataValidation = facets.dataValidation;
    this.delimitedText = facets.delimitedText;
    this.editor = facets.editor;
    this.filters = facets.filters;
    this.fill = facets.fill;
    this.find = facets.find;
    this.formatPainter = facets.formatPainter;
    this.formulaSuggestions = facets.formulaSuggestions;
    this.goTo = facets.goTo;
    this.hyperlinks = facets.hyperlinks;
    this.namedRanges = facets.namedRanges;
    this.grid = facets.grid;
    this.gridContextMenu = facets.gridContextMenu;
    this.pivotTables = facets.pivotTables;
    this.printing = facets.printing;
    this.referenceHighlights = facets.referenceHighlights;
    this.removeDuplicates = facets.removeDuplicates;
    this.selectionFacet = facets.selection;
    this.selection = facets.selection;
    this.sheetObjects = facets.sheetObjects;
    this.sheets = facets.sheets;
    this.statusBar = facets.statusBar;
    this.structural = facets.structural;
    this.tables = facets.tables;
    this.textToColumns = facets.textToColumns;
    this.trimWhitespace = facets.trimWhitespace;
    this.toolbar = facets.toolbar;

    this.engine.subscribe(() => this.syncWithEngine());
    this.syncWithEngine();
  }

  private createSessionFacets(): SessionFacets {
    let editor: EditorSessionFacet;
    let toolbar: ToolbarSessionFacet;
    const pivotCommandQueue = new PivotTableCommandQueue(
      () => this.notify(),
    );
    const conditionalFormats = new ConditionalFormatSessionFacet({
      engine: this.engine,
      getFormatSettings: () => toolbar.getSettings(),
      getFormulaArgumentSeparator: () => editor.getFormulaArgumentSeparator(),
      getState: () => this.state,
      dismissClipboardOverlay: () => this.dismissClipboardOverlay(),
      withDocumentHistory: (action) => this.withDocumentHistory(action),
    });
    const dataValidation = new DataValidationSessionFacet({
      engine: this.engine,
      getState: () => this.state,
      setDataValidationFeedback: (warning) => this.set({
        dataValidationFeedback: warning
          ? {
              kind: "warning",
              message: warning.message,
              sheetId: warning.sheetId,
              coord: { ...warning.coord },
              ...(warning.messageCode ? { messageCode: warning.messageCode } : {}),
              ...(warning.sourceError ? { sourceError: warning.sourceError } : {}),
            }
          : null,
      }),
      withDocumentHistoryResult: (action, shouldRecord) =>
        this.withDocumentHistoryResult(action, shouldRecord),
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
      withDocumentHistoryResult: (action, shouldRecord) =>
        this.withDocumentHistoryResult(action, shouldRecord),
      withCellRangeHistoryResult: (sheetId, range, action, shouldRecord) =>
        this.withCellRangeHistoryResult(sheetId, range, action, shouldRecord),
      textPastePreparationExecutor: this.textPastePreparationExecutor,
      textPasteCommitScheduler: this.textPasteCommitScheduler,
      setDataValidationFeedback: (warning) => this.set({
        dataValidationFeedback: warning
          ? {
              kind: warning.code === "dataValidationWarning" ? "warning" : "error",
              message: warning.message,
              sheetId: warning.sheetId,
              coord: { ...warning.coord },
              ...(warning.messageCode ? { messageCode: warning.messageCode } : {}),
              ...(warning.sourceError ? { sourceError: warning.sourceError } : {}),
            }
          : null,
      }),
    });
    editor = new EditorSessionFacet({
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
      withDocumentHistoryResult: (action, shouldRecord) =>
        this.withDocumentHistoryResult(action, shouldRecord),
      withCellInputHistoryResult: (sheetId, row, col, action, shouldRecord) =>
        this.withCellInputHistoryResult(
          sheetId,
          row,
          col,
          action,
          shouldRecord,
        ),
    });
    const formulaSuggestions = new FormulaSuggestionSessionFacet({
      dismissClipboardOverlay: () => this.dismissClipboardOverlay(),
      engine: this.engine,
      getState: () => this.state,
      startEditing: (initialValue) => editor.startEditing(initialValue),
    });
    const fill = new FillSessionFacet({
      dismissClipboardOverlay: () => this.dismissClipboardOverlay(),
      engine: this.engine,
      getState: () => this.state,
      setDataValidationFeedback: (warning) => this.set({
        dataValidationFeedback: warning
          ? {
              kind: "warning",
              message: warning.message,
              sheetId: warning.sheetId,
              coord: { ...warning.coord },
              ...(warning.messageCode ? { messageCode: warning.messageCode } : {}),
              ...(warning.sourceError ? { sourceError: warning.sourceError } : {}),
            }
          : null,
      }),
      withDocumentHistoryResult: (action, shouldRecord) =>
        this.withDocumentHistoryResult(action, shouldRecord),
    });
    const formatPainter = new FormatPainterSessionFacet({
      buildSelectionState: (anchor, extent) =>
        selection.internal.buildState(anchor, extent),
      dismissClipboardOverlay: () => this.dismissClipboardOverlay(),
      engine: this.engine,
      getState: () => this.state,
      setSelectionFocus: (coord) => selection.internal.setFocus(coord),
      setState: (partial) => this.set(partial),
      withDocumentHistory: (action) => this.withDocumentHistory(action),
      withDocumentHistoryResult: (action, shouldRecord) =>
        this.withDocumentHistoryResult(action, shouldRecord),
      withCellRangeHistoryResult: (sheetId, range, action, shouldRecord) =>
        this.withCellRangeHistoryResult(sheetId, range, action, shouldRecord),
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
      isFormulaMode: () => editor.isFormulaMode(),
      resetEditingState: (sheetId) => this.resetEditingState(sheetId),
      setSelectionFocus: (coord, sheetId) => selection.internal.setFocus(coord, sheetId),
      setState: (partial) => this.set(partial),
      withDocumentHistory: (action) => this.withDocumentHistory(action),
      withDocumentHistoryResult: (action, shouldRecord) =>
        this.withDocumentHistoryResult(action, shouldRecord),
    });
    const sheetObjects = new SheetObjectSessionFacet({
      buildSelectionState: (anchor, extent, sheetId) =>
        selection.internal.buildState(anchor, extent, sheetId),
      engine: this.engine,
      dismissClipboardOverlay: () => this.dismissClipboardOverlay(),
      getState: () => this.state,
      notify: () => this.notify(),
      pivotCommandQueue,
      resetEditingState: (sheetId) => this.resetEditingState(sheetId),
      setState: (partial) => this.set(partial),
      withDocumentHistory: (action) => this.withDocumentHistory(action),
      withDocumentHistoryResult: (action, shouldRecord) =>
        this.withDocumentHistoryResult(action, shouldRecord),
      withDocumentHistoryResultAsync: (action, shouldRecord) =>
        this.withDocumentHistoryResultAsync(action, shouldRecord),
    });
    const referenceHighlights = new ReferenceHighlightSessionFacet({
      getChartSourceHighlightRefs: (ranges) =>
        sheetObjects.getChartSourceHighlightRefs(ranges),
      getConditionalFormatRangeHighlightRefs: (ranges) =>
        conditionalFormats.getRangeHighlightRefs(ranges),
      getConditionalFormulaHighlightRefs: (input) =>
        conditionalFormats.getFormulaHighlightRefs(input),
      getFormulaRefs: () => editor.getFormulaRefs(),
      notify: () => this.notify(),
    });
    const grid = new GridReadSessionFacet({
      engine: this.engine,
      getActiveReferenceHighlights: () => referenceHighlights.getActiveHighlights(),
      getState: () => this.state,
    });
    selection = new SelectionSessionFacet({
      engine: this.engine,
      commitEdit: () => editor.commitEdit(),
      dismissClipboardOverlay: () => this.dismissClipboardOverlay(),
      getState: () => this.state,
      isAtRefInsertPoint: () => editor.isAtRefInsertPoint(),
      isFormulaMode: () => editor.isFormulaMode(),
      moveFormulaRef: (dRow, dCol, extend) => editor.moveFormulaRef(dRow, dCol, extend),
      setState: (partial) => this.set(partial),
      startEditing: () => editor.startEditing(),
      tabWithinActiveTable: (shift) => tables.internal.tabWithinActiveTable(shift),
      withDocumentHistory: (action) => this.withDocumentHistory(action),
      withDocumentHistoryResult: (action, shouldRecord) =>
        this.withDocumentHistoryResult(action, shouldRecord),
      withCellRangeHistoryResult: (sheetId, range, action, shouldRecord) =>
        this.withCellRangeHistoryResult(sheetId, range, action, shouldRecord),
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
    const hyperlinks = new HyperlinkSessionFacet({
      engine: this.engine,
      getState: () => this.state,
      navigateTo: (target) => goTo.goTo(target),
      notify: () => this.notify(),
      withDocumentHistoryResult: (action, shouldRecord) =>
        this.withDocumentHistoryResult(action, shouldRecord),
    });
    const namedRanges = new NamedRangeSessionFacet({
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
    const sheets = new SheetSessionFacet({
      engine: this.engine,
      buildSelectionState: (anchor, extent, sheetId) =>
        selection.internal.buildState(anchor, extent, sheetId),
      dismissClipboardOverlay: () => this.dismissClipboardOverlay(),
      getDocumentState: () => this.engine.getState(),
      getState: () => this.state,
      isFormulaMode: () => editor.isFormulaMode(),
      resetEditingState: (sheetId): SheetSessionStatePatch =>
        this.resetEditingState(sheetId),
      setSelectionFocus: (coord, sheetId) => selection.internal.setFocus(coord, sheetId),
      setState: (partial) => this.set(partial),
      withDocumentHistoryResult: (action, shouldRecord) =>
        this.withDocumentHistoryResult(action, shouldRecord),
    });
    const statusBar = new StatusBarSessionFacet({
      engine: this.engine,
      getState: () => this.state,
    });
    const printing = new PrintSessionFacet({
      engine: this.engine,
      createCellReadContext: () => grid.createCellReadContext(),
      getEffectiveCellData: (sheetId, row, col, context) =>
        grid.getEffectiveCellData(row, col, {
          sheetId,
          resolveMergeAnchor: false,
          context,
        }),
      getState: () => this.state,
      setState: (partial) => this.set(partial),
      withDocumentHistoryResult: (action, shouldRecord) =>
        this.withDocumentHistoryResult(action, shouldRecord),
    });
    const delimitedText = new DelimitedTextSessionFacet({
      engine: this.engine,
      buildSelectionState: (anchor, extent, sheetId) =>
        selection.internal.buildState(anchor, extent, sheetId),
      dismissClipboardOverlay: () => this.dismissClipboardOverlay(),
      getDocumentState: () => this.engine.getState(),
      getState: () => this.state,
      resetEditingState: (sheetId) => this.resetEditingState(sheetId),
      setSelectionFocus: (coord, sheetId) => selection.internal.setFocus(coord, sheetId),
      setState: (partial) => this.set(partial),
    });
    const textToColumns = new TextToColumnsSessionFacet({
      buildSelectionState: (anchor, extent, sheetId) =>
        selection.internal.buildState(anchor, extent, sheetId),
      dismissClipboardOverlay: () => this.dismissClipboardOverlay(),
      engine: this.engine,
      getDocumentState: () => this.engine.getState(),
      getState: () => this.state,
      resetEditingState: (sheetId) => this.resetEditingState(sheetId),
      setDataValidationFeedback: (warning) => this.set({
        dataValidationFeedback: warning
          ? {
              kind: "warning",
              message: warning.message,
              sheetId: warning.sheetId,
              coord: { ...warning.coord },
              ...(warning.messageCode ? { messageCode: warning.messageCode } : {}),
              ...(warning.sourceError ? { sourceError: warning.sourceError } : {}),
            }
          : null,
      }),
      setSelectionFocus: (coord, sheetId) => selection.internal.setFocus(coord, sheetId),
      setState: (partial) => this.set(partial),
      withDocumentHistoryResult: (action, shouldRecord) =>
        this.withDocumentHistoryResult(action, shouldRecord),
    });
    const removeDuplicates = new RemoveDuplicatesSessionFacet({
      buildSelectionState: (anchor, extent, sheetId) =>
        selection.internal.buildState(anchor, extent, sheetId),
      dismissClipboardOverlay: () => this.dismissClipboardOverlay(),
      engine: this.engine,
      getState: () => this.state,
      resetEditingState: (sheetId) => this.resetEditingState(sheetId),
      setSelectionFocus: (coord, sheetId) => selection.internal.setFocus(coord, sheetId),
      setState: (partial) => this.set(partial),
      tables,
      withDocumentHistoryResult: (action, shouldRecord) =>
        this.withDocumentHistoryResult(action, shouldRecord),
    });
    const trimWhitespace = new TrimWhitespaceSessionFacet({
      dismissClipboardOverlay: () => this.dismissClipboardOverlay(),
      engine: this.engine,
      getState: () => this.state,
      setDataValidationFeedback: (warning) => this.set({
        dataValidationFeedback: warning
          ? {
              kind: "warning",
              message: warning.message,
              sheetId: warning.sheetId,
              coord: { ...warning.coord },
              ...(warning.messageCode ? { messageCode: warning.messageCode } : {}),
              ...(warning.sourceError ? { sourceError: warning.sourceError } : {}),
            }
          : null,
      }),
      withDocumentHistoryResult: (action, shouldRecord) =>
        this.withDocumentHistoryResult(action, shouldRecord),
    });
    const structural = new StructuralSessionFacet({
      engine: this.engine,
      buildSelectionState: (anchor, extent) => selection.internal.buildState(anchor, extent),
      dismissClipboardOverlay: () => this.dismissClipboardOverlay(),
      getState: () => this.state,
      isFormulaMode: () => editor.isFormulaMode(),
      setSelectionFocus: (coord) => selection.internal.setFocus(coord),
      setState: (partial) => this.set(partial),
      withDocumentHistory: (action) => this.withDocumentHistory(action),
      withDocumentHistoryResult: (action, shouldRecord) =>
        this.withDocumentHistoryResult(action, shouldRecord),
    });
    const pivotTables = new PivotTableSessionFacet({
      engine: this.engine,
      buildSelectionState: (anchor, extent, sheetId) =>
        selection.internal.buildState(anchor, extent, sheetId),
      dismissClipboardOverlay: () => this.dismissClipboardOverlay(),
      getState: () => this.state,
      notify: () => this.notify(),
      pivotCommandQueue,
      resetEditingState: (sheetId) => this.resetEditingState(sheetId),
      setSelectionFocus: (coord, sheetId) =>
        selection.internal.setFocus(coord, sheetId),
      setState: (partial) => this.set(partial),
      withDocumentHistory: (action) => this.withDocumentHistory(action),
      withDocumentHistoryResult: (action, shouldRecord) =>
        this.withDocumentHistoryResult(action, shouldRecord),
      withDocumentHistoryResultAsync: (action, shouldRecord) =>
        this.withDocumentHistoryResultAsync(action, shouldRecord),
    });
    toolbar = new ToolbarSessionFacet({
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
      setDataValidationFeedback: (feedback) => this.set({
        dataValidationFeedback: feedback
          ? {
              ...feedback,
              coord: { ...feedback.coord },
            }
          : null,
      }),
      setSelectionFocus: (coord) => selection.internal.setFocus(coord),
      setState: (partial) => this.set(partial),
      undo: () => this.undo(),
      withDocumentHistory: (action) => this.withDocumentHistory(action),
      withDocumentHistoryResult: (action, shouldRecord) =>
        this.withDocumentHistoryResult(action, shouldRecord),
      withCellRangeHistoryResult: (sheetId, range, action, shouldRecord) =>
        this.withCellRangeHistoryResult(sheetId, range, action, shouldRecord),
      withRangeMutationHistoryResult: (
        sheetId,
        range,
        effect,
        action,
        shouldRecord,
      ) => this.withRangeMutationHistoryResult(
        sheetId,
        range,
        effect,
        action,
        shouldRecord,
      ),
    });
    const gridContextMenu = new GridContextMenuSessionFacet({
      engine: this.engine,
      clipboard,
      dismissClipboardOverlay: () => this.dismissClipboardOverlay(),
      filters,
      fill,
      hyperlinks,
      getState: () => this.state,
      pivotTables,
      removeDuplicates,
      trimWhitespace,
      structural,
      tables,
      toolbar,
    });
    return {
      conditionalFormats,
      clipboard,
      dataValidation,
      delimitedText,
      editor,
      filters,
      fill,
      find,
      formatPainter,
      formulaSuggestions,
      goTo,
      hyperlinks,
      namedRanges,
      grid,
      gridContextMenu,
      pivotTables,
      printing,
      referenceHighlights,
      removeDuplicates,
      selection,
      sheetObjects,
      sheets,
      statusBar,
      structural,
      tables,
      textToColumns,
      trimWhitespace,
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
   * Registers a listener that fires when session state changes.
   */
  subscribe(listener: SessionListener): () => void {
    this.listeners.add(listener);
    return () => this.listeners.delete(listener);
  }

  /** Returns a detached, format-neutral document for a host-owned adapter. */
  createWorkbookDocument(): WorkbookDocument {
    return this.engine.createWorkbookDocument();
  }

  private notify(): void {
    for (const listener of this.listeners) {
      try {
        listener();
      } catch (error) {
        try {
          this.onListenerError(error);
        } catch (reportingError) {
          // A host reporter is observational and must not prevent later
          // subscribers from seeing an already published session state.
          console.error(
            "Spreadsheet session listener-error reporter failed.",
            reportingError,
          );
        }
      }
    }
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
      historyHeadVersion: this.state.historyHeadVersion,
    };
  }

  private setHistoryState(partial: Partial<HistoryState>): void {
    this.set(partial);
  }

  private withDocumentHistory(action: () => void): void {
    withHistory(
      () => this.engine.captureDocumentHistoryCheckpoint(),
      () => this.getHistoryState(),
      (history) => this.setHistoryState(history),
      action,
    );
    this.captureAsyncHistoryHeadSnapshot();
  }

  private withDocumentHistoryResult<T>(
    action: () => T,
    shouldRecord?: (result: T) => boolean,
  ): T {
    const result = withHistoryResult(
      () => this.engine.captureDocumentHistoryCheckpoint(),
      () => this.getHistoryState(),
      (history) => this.setHistoryState(history),
      action,
      shouldRecord,
    );
    this.captureAsyncHistoryHeadSnapshot();
    return result;
  }

  private withCellInputHistoryResult<T>(
    sheetId: string,
    row: number,
    col: number,
    action: () => T,
    shouldRecord?: (result: T) => boolean,
  ): T {
    if (
      this.asyncDocumentHistoryDepth > 0
      || !this.engine.canUseCellSnapshotHistory(sheetId)
    ) {
      return this.withDocumentHistoryResult(action, shouldRecord);
    }
    return withCellHistoryResult(
      { sheetId, row, col },
      () => this.engine.captureCellHistoryCheckpoint(sheetId, row, col),
      () => this.getHistoryState(),
      (history) => this.setHistoryState(history),
      action,
      shouldRecord,
    );
  }

  private withCellRangeHistoryResult<T>(
    sheetId: string,
    range: SelectionRange,
    action: () => T,
    shouldRecord?: (result: T) => boolean,
  ): T {
    if (
      this.asyncDocumentHistoryDepth > 0
      || !this.engine.canUseCellRangeSnapshotHistory(sheetId)
    ) {
      return this.withDocumentHistoryResult(action, shouldRecord);
    }
    return withCellRangeHistoryResult(
      { sheetId, range },
      () => this.engine.captureCellRangeHistoryCheckpoint(sheetId, range),
      () => this.getHistoryState(),
      (history) => this.setHistoryState(history),
      action,
      shouldRecord,
    );
  }

  private withRangeMutationHistoryResult<T>(
    sheetId: string,
    range: SelectionRange,
    effect: WorkbookMutationEffect,
    action: () => T,
    shouldRecord?: (result: T) => boolean,
  ): T {
    if (getWorkbookMutationHistoryScope(effect) !== "cell-range") {
      return this.withDocumentHistoryResult(action, shouldRecord);
    }
    return this.withCellRangeHistoryResult(
      sheetId,
      range,
      action,
      shouldRecord,
    );
  }

  private async withDocumentHistoryResultAsync<T>(
    action: () => Promise<T>,
    shouldRecord?: (result: T) => boolean,
  ): Promise<T> {
    if (this.asyncDocumentHistoryDepth === 0) {
      this.asyncHistoryHeadSnapshot = undefined;
    }
    this.asyncDocumentHistoryDepth += 1;
    try {
      const result = await withHistoryResultAsync(
        () => this.engine.captureDocumentHistoryCheckpoint(),
        () => this.getHistoryState(),
        (history) => this.setHistoryState(history),
        action,
        shouldRecord,
        () => this.asyncHistoryHeadSnapshot,
      );
      this.captureAsyncHistoryHeadSnapshot();
      return result;
    } finally {
      this.asyncDocumentHistoryDepth -= 1;
      if (this.asyncDocumentHistoryDepth === 0) {
        this.asyncHistoryHeadSnapshot = undefined;
      }
    }
  }

  private captureAsyncHistoryHeadSnapshot(): void {
    if (this.asyncDocumentHistoryDepth > 0) {
      this.asyncHistoryHeadSnapshot = this.engine.captureDocumentHistoryCheckpoint();
    }
  }

  private syncWithEngine(): void {
    const document = this.engine.getState();
    const firstVisibleSheetId = document.sheetOrder.find(
      (sheetId) => document.sheets[sheetId]?.visibility !== "hidden",
    ) ?? document.sheetOrder[0];
    const activeSheet = document.sheets[this.state.activeSheetId];
    const nextActiveSheetId =
      activeSheet && activeSheet.visibility !== "hidden"
        ? this.state.activeSheetId
        : firstVisibleSheetId;

    const editingSheetMissing =
      this.state.editingSheetId !== null
      && (
        !document.sheets[this.state.editingSheetId]
        || document.sheets[this.state.editingSheetId]?.visibility === "hidden"
      );
    const selectedObject = this.state.selectedSheetObjectId
      ? document.sheetObjects[this.state.selectedSheetObjectId]
      : null;
    const selectedObjectInvalid = this.state.selectedSheetObjectId !== null
      && (
        !selectedObject
        || selectedObject.sheetId !== nextActiveSheetId
        || !document.sheets[selectedObject.sheetId]
      );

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
        editValidationError: null,
        editValidationMessageCode: null,
        editValidationSourceError: null,
        editCursorPos: 0,
        formulaRefAnchor: null,
        formulaRefCurrent: null,
        formulaRefSheetId: null,
        formulaRefInsertPos: 0,
        formulaRefLength: 0,
        editorSelectionStart: 0,
        editorSelectionEnd: 0,
        selectedSheetObjectId: null,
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
        selectedSheetObjectId: null,
      });
      return;
    }

    if (selectedObjectInvalid) {
      this.set({ selectedSheetObjectId: null });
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
      editValidationError: null,
      editValidationMessageCode: null,
      editValidationSourceError: null,
      dataValidationFeedback: null,
      editCursorPos: 0,
      ...this.resetFormulaRefState(),
      editorSelectionStart: 0,
      editorSelectionEnd: 0,
      ...this.resetFormulaAssistState(),
    };
  }

  /** Restores the previous engine-owned checkpoint from session history. */
  undo(): void {
    undoHistory(
      () => this.getHistoryState(),
      (history) => this.setHistoryState(history),
      (entry, direction) => this.applyHistoryEntry(entry, direction),
    );
    this.captureAsyncHistoryHeadSnapshot();
    this.dismissClipboardOverlay();
  }

  /** Reapplies an engine-owned checkpoint that was previously undone. */
  redo(): void {
    redoHistory(
      () => this.getHistoryState(),
      (history) => this.setHistoryState(history),
      (entry, direction) => this.applyHistoryEntry(entry, direction),
    );
    this.captureAsyncHistoryHeadSnapshot();
    this.dismissClipboardOverlay();
  }

  private applyHistoryEntry(entry: HistoryEntry, direction: "undo" | "redo"): void {
    if (entry.kind === "snapshot") {
      if (!this.engine.restoreHistoryCheckpoint(
        direction === "undo" ? entry.before : entry.after,
      )) {
        throw new Error("Workbook rejected its own document history checkpoint.");
      }
      return;
    }
    if (entry.kind === "cellRange") {
      if (direction === "undo") {
        entry.after ??= this.engine.captureCellRangeHistoryCheckpoint(
          entry.sheetId,
          entry.range,
        );
        if (!this.engine.restoreHistoryCheckpoint(entry.before)) {
          throw new Error("Workbook rejected its own range history checkpoint.");
        }
      } else if (entry.after) {
        if (!this.engine.restoreHistoryCheckpoint(entry.after)) {
          throw new Error("Workbook rejected its own range history checkpoint.");
        }
      }
      return;
    }
    if (!this.engine.restoreHistoryCheckpoint(
      direction === "undo" ? entry.before : entry.after,
    )) {
      throw new Error("Workbook rejected its own cell history checkpoint.");
    }
  }
}

function shallowEqualSessionState(a: SessionState, b: SessionState): boolean {
  return (
    a.activeSheetId === b.activeSheetId &&
    a.selection === b.selection &&
    a.editingCell === b.editingCell &&
    a.editingSheetId === b.editingSheetId &&
    a.editValue === b.editValue &&
    a.editValidationError === b.editValidationError &&
    a.editValidationMessageCode === b.editValidationMessageCode &&
    a.editValidationSourceError === b.editValidationSourceError &&
    a.dataValidationFeedback === b.dataValidationFeedback &&
    a.editCursorPos === b.editCursorPos &&
    a.formulaRefAnchor === b.formulaRefAnchor &&
    a.formulaRefCurrent === b.formulaRefCurrent &&
    a.formulaRefSheetId === b.formulaRefSheetId &&
    a.formulaRefInsertPos === b.formulaRefInsertPos &&
    a.formulaRefLength === b.formulaRefLength &&
    a.undoStack === b.undoStack &&
    a.redoStack === b.redoStack &&
    a.historyHeadVersion === b.historyHeadVersion &&
    a.clipboard === b.clipboard &&
    a.clipboardMode === b.clipboardMode &&
    a.clipboardOverlayVisible === b.clipboardOverlayVisible &&
    a.formatPainter === b.formatPainter &&
    a.nextBorderColor === b.nextBorderColor &&
    a.nextBorderWidth === b.nextBorderWidth &&
    a.nextBorderLineStyle === b.nextBorderLineStyle &&
    a.editorSelectionStart === b.editorSelectionStart &&
    a.editorSelectionEnd === b.editorSelectionEnd &&
    a.formulaAutocompleteIndex === b.formulaAutocompleteIndex &&
    a.formulaSignatureOptionIndex === b.formulaSignatureOptionIndex &&
    a.recentGoToTargets === b.recentGoToTargets &&
    a.selectedSheetObjectId === b.selectedSheetObjectId &&
    a.printScope === b.printScope
  );
}
