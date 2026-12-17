import {getWholeAxisSelection, toWholeAxisCommandRanges, toRuntimeCellRange} from "./workbook-selection-axes";
import {normalizeWorksheetZoom, WORKSHEET_ZOOM_DEFAULT, WORKSHEET_ZOOM_STEP} from "@msheet/core/spreadsheet-defaults";
import {WorkbookSlicerCommandQueue} from "./workbook-slicer-command-queue";
import {WorkbookSlicerCommandFeedback, type WorkbookSlicerCommandFeedbackReadModel} from "./workbook-slicer-command-feedback";
import {WorkbookPivotCommandQueue} from "./workbook-pivot-command-queue";
import {getWorkbookHeaderResizeReadModel, type WorkbookHeaderAutoFitResolver} from "./workbook-header-resize";
import type {WorkbookRowHeightResolver, WorkbookCommandSubmission} from "@msheet/workbook-runtime";
import {resolveWorkbookPivotSelection, type WorkbookPivotSelectionCommand} from "./workbook-pivot-selection";
import {stepWorkbookFontSize} from "./workbook-format-options";
import {getWorkbookSheetCommandFeedback, type WorkbookSheetCommandFeedbackReadModel} from "./workbook-sheet-command-feedback";
import {getWorkbookFormulaSuggestionsReadModel, WORKBOOK_FORMULA_SUGGESTION_FUNCTIONS, type WorkbookFormulaSuggestionFunction} from "./workbook-formula-suggestions";
import {prepareWorkbookTextToColumns, type WorkbookTextToColumnsCommand} from "./workbook-text-to-columns";
import {getWorkbookImportedSheetName} from "./workbook-import-rows";
import type {WorkbookRowImportOptions} from "@msheet/workbook-runtime";
import type {WorkbookPivotDetailsCommand} from "./workbook-pivot-details";
import {completeWorkbookTableStructureEdit, type WorkbookTableColumnCommand, type WorkbookTableRowCommand} from "./workbook-toolbar-table";
import type {FormulaFunctionPack} from "@msheet/formula/function-pack";
import {captureWorkbookFormulaFunctionPacks, type WorkbookFormulaFunctionPacks} from "@msheet/workbook-runtime";
import {MAX_WORKBOOK_DUPLICATE_CLEANUP_CELLS, type WorkbookRemoveDuplicatesCommand} from "./workbook-remove-duplicates";
import {prepareWorkbookNamedRangeCommand, type WorkbookNamedRangeCommandResult} from "./workbook-named-range-command";
import type {NamedRangeCommand} from "./named-range-types";
import {formatWorkbookNamedRangeReference} from "./workbook-named-range-reference";
import {prepareWorkbookCellShiftSelection, getWorkbookCellShiftReadModel, type WorkbookCellShiftSelectionCommand, type WorkbookCellShiftAvailabilityReadModel} from "./workbook-cell-shift-selection";
import {type WorkbookTrimWhitespaceCommand} from "./workbook-trim-whitespace";
import {resolveWorkbookContextMenuSelection, getWorkbookContextMenuReadModel, type WorkbookContextMenuTarget, type WorkbookContextMenuReadModel} from "./workbook-context-menu";
import {prepareWorkbookOutline, type WorkbookOutlineCommand} from "./workbook-outline";
import {reconcileWorkbookOutlineSelection} from "./workbook-axis-visibility";
import {prepareWorkbookAxisVisibility, completeWorkbookAxisVisibility, type WorkbookAxisVisibilityCommand} from "./workbook-axis-visibility";
import {prepareWorkbookSpliceSelection, type WorkbookSpliceSelectionCommand} from "./workbook-splice-selection";
import {prepareWorkbookPasteSpecial} from "./workbook-paste-special";
import type {WorkbookCommandIdentity, WorkbookPasteSpecialOptions} from "@msheet/workbook-runtime";
import {exportWorkbookRangeDocument, type WorkbookRangeDocument} from "@msheet/workbook-runtime";
import {prepareWorkbookClipboardDocuments} from "./workbook-clipboard-document";
import {prepareWorkbookAutofill, type WorkbookAutofillCommand} from "./workbook-autofill";
import type {SpreadsheetPrintScope} from "./print-read-model";
import {prepareWorkbookPrintSettings, type WorkbookPrintSettingsCommand} from "./workbook-print-settings";
import {prepareWorkbookProtection, type WorkbookProtectionCommand} from "./workbook-protection";
import {prepareWorkbookNote, type WorkbookNoteCommand} from "./workbook-note";
import {prepareWorkbookHyperlink, type WorkbookHyperlinkCommand} from "./workbook-hyperlink";
import {prepareWorkbookImageAnchor, type WorkbookImageAnchorCommand} from "./workbook-image-anchor";
import {
  resolveWorkbookPivotChartReport,
  type WorkbookOpenPivotChartReportCommand,
} from "./workbook-pivot-chart-fields";
import {
  prepareWorkbookPivotChartConversion,
  type WorkbookPivotChartConversionCommand,
} from "./workbook-pivot-chart-conversion";
import {prepareWorkbookTimelineRange, type WorkbookTimelineRangeCommand} from "./workbook-timeline";
import {prepareWorkbookSlicerEditor, type WorkbookSlicerEditorCommand} from "./workbook-slicer-editor";
import type {WorkbookInsertSlicerCommand} from "./workbook-slicer-insertion";
import {prepareWorkbookSlicerAnchor, type WorkbookSlicerAnchorCommand} from "./workbook-slicer-anchor";
import {prepareWorkbookSlicerSelection, type WorkbookSlicerSelectionCommand} from "./workbook-slicer";
import type {WorkbookInsertPivotCommand} from "./workbook-pivot-insertion";
import {prepareWorkbookPivotEditor, isBackgroundWorkbookPivotEditorCommand, type WorkbookPivotEditorCommand} from "./workbook-pivot-editor";
import {
  prepareWorkbookChartCategoryColor,
  type WorkbookChartCategoryColorCommand,
} from "./workbook-chart-category";
import {
  captureWorkbookChartReferenceHighlightSource,
  type WorkbookChartReferenceHighlightSource,
} from "./workbook-chart-reference-highlights";
import {prepareWorkbookChartType, type WorkbookChartTypeCommand} from "./workbook-chart-type";
import {
  prepareWorkbookChartSeriesEdit,
  type WorkbookChartSeriesEditCommand,
} from "./workbook-chart-series-edit";
import {
  prepareWorkbookChartSeriesPresentation,
  type WorkbookChartSeriesPresentationCommand,
} from "./workbook-chart-series-presentation";
import {prepareWorkbookChartSource, type WorkbookChartSourceCommand} from "./workbook-chart-source";
import {
  prepareWorkbookChartPresentation,
  type WorkbookChartPresentationCommand,
} from "./workbook-chart-presentation";
import {prepareWorkbookChartAnchor, type WorkbookChartAnchorCommand} from "./workbook-chart-anchor";
import type {WorkbookInsertChartCommand} from "./workbook-chart-insertion";
import {
  createWorkbookValidationFeedback,
  type WorkbookValidationFeedbackReadModel,
} from "./workbook-validation-feedback";
import {
  prepareWorkbookValidationListCommand,
  type WorkbookValidationListCommand,
} from "./workbook-validation-list";
import {
  captureWorkbookConditionalFormatReference,
  type WorkbookConditionalFormatReference,
} from "./workbook-reference-highlights";
import {
  captureWorkbookClipboard,
  captureWorkbookFormatting,
  prepareWorkbookClipboardPaste,
  completeWorkbookClipboardSelection,
  type WorkbookClipboardSource,
  type WorkbookInsertCutCommand,
  type WorkbookInsertCopiedCommand,
  type WorkbookClipboardReadModel,
  type WorkbookCopyResult,
  type WorkbookCutResult,
} from "./workbook-clipboard";
import {prepareWorkbookTableResizeCommand, type WorkbookTableResizeCommand} from "./workbook-table-resize";
import {prepareWorkbookRangeFilterCommand, type WorkbookRangeFilterCommand} from "./workbook-range-filter";
import { selectWorkbookCell } from "./workbook-navigation";
import {
  chooseNextWorkbookFindMatch,
  findWorkbookSessionCells,
  findNextWorkbookSessionCell,
  type WorkbookSessionReplaceOptions,
  type WorkbookReplaceAllResult,
  type WorkbookReplaceResult,
  type WorkbookReplaceAndFindResult,
  type WorkbookSessionFindOptions,
  type WorkbookFindAllResult,
  type WorkbookFindNextResult,
} from "./workbook-find";
import { prepareWorkbookTableCreation, type WorkbookCreateTableResult } from "./workbook-create-table";
import { normalizeWorkbookEditSelection, type WorkbookEditReadModel } from "./workbook-edit-state";
import { navigateWorkbookSelection, resolveWholeArea, resolveWorkbookHeaderActiveCell, type WorkbookNavigationDirection } from "./workbook-navigation";
import { prepareWorkbookTabNavigation } from "./workbook-tab-navigation";
import { canPickWorkbookFormulaReference, prepareWorkbookReferencePick } from "./workbook-reference-picking";
import { captureWorkbookReferencePickRequest, getWorkbookReferencePickReadModel, type WorkbookReferencePickCommitResult,
  type WorkbookReferencePickRequest, type WorkbookReferencePickState } from "./workbook-reference-pick";
import { getWorkbookFormulaAssistReadModel } from "./workbook-formula-assist";
import { getWorkbookCheckboxReadModel, type WorkbookCheckboxCommand } from "./workbook-checkbox";
import { prepareWorkbookTableFilterCommand, type WorkbookTableFilterCommand } from "./workbook-table-filter";
import { applyFormulaAutocompleteSuggestion } from "@msheet/formula-language";
import { coordToLabel } from "@msheet/core/cell-address";
import { CalculationLimitError } from "@msheet/workbook-runtime";
import { createSelection } from "@msheet/core/selection";
import { resolveMergeAnchor, expandBoundsToMergedRegions } from "@msheet/core/merges";
import { areBoundsEqual, normalizeBounds } from "@msheet/core/bounds";
import { resolveWorkbookReferenceInput, type WorkbookReferenceInputResult } from "./workbook-reference-input";
import { getWorkbookGoToTargetLabel } from "./workbook-go-to-read-model";
import { prepareWorkbookNameBoxSubmission, type WorkbookNameBoxCommitResult } from "./workbook-name-box";
import { getNamedRangeStorageKey } from "@msheet/core/named-ranges";
import { createBorderStyle, type BorderPreset } from "@msheet/core/borders";
import {colorSpecsEqual, normalizeColorSpec} from "@msheet/core/colors";
import type { BorderStyle } from "@msheet/core/types";
import { stepDisplayFormatFractionDigits } from "@msheet/formula/display-format";
import { ownData, type Immutable } from "@msheet/core/owned-data";
import type { SelectionState, CellRange } from "@msheet/core/types";
import {invertWorkbookStructuralChanges, rebaseWorkbookRangeTarget, restoreWorkbookRangeTarget, type WorkbookRangeTargetState} from "./workbook-range-target";
import {
  initializeWorkbookNavigation,
  type WorkbookSessionNavigation,
  rebaseWorkbookSelectionMemory,
  reconcileWorkbookSelectionMemory,
  type WorkbookSelectionMemory,
  reconcileWorkbookSessionSelection,
  selectWorkbookSessionRange,
  sameWorkbookSessionSelection,
  type WorkbookSessionSelection,
} from "./workbook-session-selection";
import { createWorkbookRuntime, loadWorkbookRuntime, loadPreparedWorkbookRuntime, type PreparedWorkbookLoad, type WorkbookLoadMechanics, type WorkbookRuntime, type WorkbookRuntimeOptions,
  type WorkbookLoadOptions, type WorkbookFillOptions, type WorkbookCommand, type WorkbookCommandOutcome, type WorkbookHistoryChange,
  type WorkbookReplacementOptions, type WorkbookFindMatch, type WorkbookSpecialCellKind, type WorkbookSpecialCellOptions, type WorkbookSnapshot, type CommandRejection, type CellFormattingPatch } from "@msheet/workbook-runtime";
import { WorkbookCommandOwner } from "./workbook-command-owner";
import { prepareWorkbookTextPaste } from "./workbook-text-paste";
import { prepareWorkbookReplacementCommands } from "./workbook-replacement-commands";
import type { WorkbookHistoryReadModel } from "./workbook-history-timeline";

export type WorkbookHeaderSelection = {readonly kind: "row" | "column"; readonly index: number} | {readonly kind: "all"};
export interface WorkbookSelectionFocus {readonly row: number; readonly col: number; readonly axis?: "row" | "column" | "none"}
export interface WorkbookSessionSnapshot extends WorkbookSessionSelection {
  readonly cellShiftAvailability: WorkbookCellShiftAvailabilityReadModel | null;
  readonly pendingCommandCount: number;
  /** Earliest revision connected to this head exclusively by transparent publications. */
  readonly historyTransparentRevisionBase: number;
  readonly pendingSlicerSourceIds: readonly string[];
  readonly slicerCommandFeedback: readonly WorkbookSlicerCommandFeedbackReadModel[];
  readonly printScope: SpreadsheetPrintScope;
  readonly chartReference: Immutable<WorkbookChartReferenceHighlightSource> | null;
  readonly selectedSheetObjectId: string | null;
  readonly validationFeedback: WorkbookValidationFeedbackReadModel | null;
  readonly sheetCommandFeedback: WorkbookSheetCommandFeedbackReadModel | null;
  readonly conditionalFormatReference: Immutable<WorkbookConditionalFormatReference> | null;
  /** The field picking a reference from the grid, if any (read it through `getWorkbookReferencePickReadModel`). */
  readonly referencePick: Immutable<WorkbookReferencePickState> | null;
  readonly selectionFocus: WorkbookSelectionFocus;
  readonly workbook: WorkbookSnapshot;
  readonly history: WorkbookHistoryReadModel;
  readonly editing: WorkbookEditReadModel | null;
  readonly borderStyle: Immutable<BorderStyle>;
  readonly recentGoToTargets: readonly string[];
  readonly clipboardOverlayVisible: boolean;
  readonly formatPainter: WorkbookClipboardReadModel | null;
  readonly clipboard: WorkbookClipboardReadModel | null;
  readonly pasteSpecialClipboard: WorkbookClipboardReadModel | null;
}
export type {WorkbookRangeTargetState};
export type WorkbookRangeTarget = Extract<WorkbookRangeTargetState, {status: "resolved"}>;
export interface WorkbookRangeTargetTracker {
  /** The target now (resolved, or lost with the worksheet it had); null once disposed or the session is disposed. */
  read(): WorkbookRangeTargetState | null;
  dispose(): void;
}
/** Saves a data validation editor's operation only if the workbook is still at `expectedRevision` when it runs. */
export type WorkbookDataValidationSaveCommand = {readonly kind: "session.saveDataValidation"; readonly expectedRevision: number;
  readonly operation: Extract<WorkbookCommand, {kind: "dataValidation.apply" | "dataValidation.clearRanges"}>};
/** Session commands may include navigation intent in addition to workbook work. */
export type WorkbookConfirmedMergeCommand = {readonly kind: "session.confirmMerge"; readonly sheetId: string; readonly range: Immutable<CellRange>;
  readonly mode: "all" | "horizontal" | "vertical"; readonly expectedRevision: number};
export type WorkbookSessionCommand = WorkbookCommand
  | WorkbookTextToColumnsCommand
  | WorkbookTableColumnCommand
  | WorkbookTableRowCommand
  | WorkbookRemoveDuplicatesCommand
  | WorkbookTrimWhitespaceCommand
  | WorkbookOutlineCommand
  | WorkbookAxisVisibilityCommand
  | WorkbookSpliceSelectionCommand
  | WorkbookCellShiftSelectionCommand
  | WorkbookAutofillCommand
  | WorkbookPrintSettingsCommand
  | WorkbookHyperlinkCommand
  | WorkbookProtectionCommand
  | WorkbookNoteCommand
  | WorkbookPivotEditorCommand
  | WorkbookPivotSelectionCommand
  | WorkbookPivotDetailsCommand
  | WorkbookInsertPivotCommand
  | WorkbookInsertChartCommand
  | WorkbookOpenPivotChartReportCommand
  | WorkbookPivotChartConversionCommand
  | WorkbookTimelineRangeCommand
  | WorkbookSlicerEditorCommand
  | WorkbookInsertSlicerCommand
  | WorkbookSlicerAnchorCommand
  | WorkbookSlicerSelectionCommand
  | WorkbookImageAnchorCommand
  | WorkbookChartAnchorCommand
  | WorkbookChartPresentationCommand
  | WorkbookChartSourceCommand
  | WorkbookChartSeriesPresentationCommand
  | WorkbookChartSeriesEditCommand
  | WorkbookChartTypeCommand
  | WorkbookChartCategoryColorCommand
  | WorkbookConfirmedMergeCommand
  | WorkbookDataValidationSaveCommand
  | WorkbookTableResizeCommand
  | WorkbookTableFilterCommand
  | WorkbookRangeFilterCommand
  | {readonly kind: "session.pasteSpecial"; readonly options: WorkbookPasteSpecialOptions}
  | WorkbookInsertCutCommand
  | WorkbookInsertCopiedCommand
  | {readonly kind: "session.pasteClipboard"}
  | {readonly kind: "session.pasteText"; readonly text: string}
  | WorkbookValidationListCommand
  | WorkbookCheckboxCommand
  | {readonly kind: "session.duplicateSheet"; readonly sheetId: string; readonly beforeSheetId: string | null}
  | {readonly kind: "session.duplicateObject"; readonly objectId: string; readonly expectedRevision: number}
  | {readonly kind: "session.fillSelection"; readonly options: WorkbookFillOptions}
  | {readonly kind: "session.formatSelection"; readonly format: CellFormattingPatch}
  | {readonly kind: "session.clearSelection"; readonly mode: "content" | "formatting" | "all"}
  | {readonly kind: "session.toggleTextStyle"; readonly style: "bold" | "italic" | "underline" | "strikethrough"}
  | {readonly kind: "session.stepDecimalPlaces"; readonly delta: -1 | 1}
  | {readonly kind: "session.stepFontSize"; readonly delta: -1 | 1}
  | {readonly kind: "session.stepZoom"; readonly sheetId: string; readonly delta: -1 | 1}
  | {readonly kind: "session.borderPreset"; readonly preset: BorderPreset};
export interface WorkbookSession {
  requestCellShiftAvailability(): Promise<void>;
  /** Capture trusted host extensions now, then install through session ordering. */
  setFormulaFunctionPacks(packs: readonly FormulaFunctionPack[]): Promise<WorkbookCommandOutcome>;
  setPrintScope(scope: SpreadsheetPrintScope): boolean;
  setChartReference(source: WorkbookChartReferenceHighlightSource | null): void;
  clearValidationFeedback(id?: number): void;
  setConditionalFormatReference(source: WorkbookConditionalFormatReference | null): void;
  /** Start picking a reference for a field, capturing the selection to restore when the pick ends. Starting another
   * field's pick while one is active keeps the first captured selection. False while a cell edit is open. */
  beginReferencePick(request: WorkbookReferencePickRequest): boolean;
  /** End the pick with the projected reference and restore the captured selection; an owner-only field picking on
   * another sheet is rejected and keeps picking. */
  commitReferencePick(): WorkbookReferencePickCommitResult;
  /**
   * Follows a captured range target (an inspector panel's "Applies to") through row/column splices, cell shifts, undo and
   * redo, including undo of edits made before the capture. A range wholly deleted is dropped and a partly deleted one
   * shrinks; once nothing is left, or its position cannot be known (a cell shift across part of it, its worksheet
   * deleted), the target is lost until an undo restores it. Like the selection memory, cut/paste moves are not tracked.
   * Inspector panels with a captured range (data validation; later conditional formatting and chart sources) use this.
   */
  trackRangeTarget(sheetId: string, selection: Immutable<SelectionState>): WorkbookRangeTargetTracker;
  /** End the pick without a reference and restore the captured selection. A field abandoned because its surface
   * closed passes `reselectObject: false`: the cells are restored but a selected object is not, so its panel stays closed. */
  cancelReferencePick(options?: {readonly reselectObject?: boolean}): boolean;
  /** A selection gesture on the grid during the pick: the selection is picked from now on, even the captured one (the
   * user clicked the cell that was already selected). False when no pick is active. */
  markReferencePickGesture(): boolean;
  copySelection(): WorkbookCopyResult;
  cutSelection(): WorkbookCutResult;
  pasteClipboard(): Promise<WorkbookCommandOutcome>;
  captureFormatPainter(): {readonly status: "captured"} | import("@msheet/workbook-runtime").CommandRejection;
  cancelFormatPainter(): boolean;
  paintFormats(): Promise<WorkbookCommandOutcome>;
  pasteSpecial(options: WorkbookPasteSpecialOptions): Promise<WorkbookCommandOutcome>;
  pasteSpecialDocuments(input: unknown, options: WorkbookPasteSpecialOptions): Promise<WorkbookCommandOutcome>;
  exportClipboardDocuments(): readonly Immutable<WorkbookRangeDocument>[] | null;
  pasteClipboardDocuments(input: unknown): Promise<WorkbookCommandOutcome>;
  clearClipboard(): void;
  dismissClipboardOverlay(): void;
  pasteText(text: string): Promise<WorkbookCommandOutcome>;
  snapshot(): WorkbookSessionSnapshot;
  /** Local navigation only; contains no document content or edit/clipboard state. */
  captureNavigation(): WorkbookSessionNavigation;
  startFormulaSuggestion(functionKind: WorkbookFormulaSuggestionFunction): boolean;
  beginEdit(initialInput?: string): void;
  setEditInput(input: string, selectionStart?: number, selectionEnd?: number): void;
  setEditSelection(start: number, end: number): void;
  insertEditText(text: string): void;
  setFormulaAssistIndex(menu: "autocomplete" | "signature", index: number): boolean;
  applyFormulaCompletion(key: string): boolean;
  applyFormulaSignatureOption(value: string): boolean;
  handleFormulaAssistKey(key: string): boolean;
  pickFormulaReference(sheetId: string, cell: {readonly row: number; readonly col: number}, extend?: boolean, axis?: "row" | "column" | "all"): boolean;
  finishFormulaReference(): void;
  canPickFormulaReference(): boolean;
  moveFormulaReference(direction: WorkbookNavigationDirection, extend?: boolean): boolean;
  cancelEdit(): void;
  commitEdit(): Promise<WorkbookCommandOutcome | null>;
  commitEditAndNavigate(direction: WorkbookNavigationDirection): Promise<WorkbookCommandOutcome | null>;
  commitEditAndTab(backwards?: boolean): Promise<WorkbookCommandOutcome | null>;
  commitEditAndSelect(sheetId: string, selection: Immutable<SelectionState>): Promise<WorkbookCommandOutcome | null>;
  moveSheetBefore(sheetId: string, beforeSheetId: string | null): Promise<WorkbookCommandOutcome>;
  duplicateSheet(sheetId: string, beforeSheetId: string | null): Promise<WorkbookCommandOutcome>;
  fillSelection(options: WorkbookFillOptions): Promise<WorkbookCommandOutcome>;
  formatSelection(format: CellFormattingPatch): Promise<WorkbookCommandOutcome>;
  clearSelection(mode: "content" | "formatting" | "all"): Promise<WorkbookCommandOutcome>;
  setBorderStyle(style: Partial<BorderStyle>): void;
  applyBorderPreset(preset: BorderPreset): Promise<WorkbookCommandOutcome>;
  /** With `sheetId` (the dialog's owner sheet) a reference to another sheet is rejected as `otherSheet`. */
  createTableFromReference(reference: string, hasHeaders: boolean, sheetId?: string): Promise<WorkbookCreateTableResult>;
  createSheet(name: string, index?: number): Promise<WorkbookCommandOutcome>;
  importRows(name: string, rows: readonly (readonly string[])[], options?: WorkbookRowImportOptions): Promise<WorkbookCommandOutcome>;
  activateSheet(sheetId: string): void;
  prepareContextMenu(sheetId: string, target: WorkbookContextMenuTarget): Promise<{readonly status: "ready"; readonly snapshot: WorkbookSessionSnapshot; readonly readModel: WorkbookContextMenuReadModel} | {readonly status: "rejected"; readonly code: string; readonly message: string}>;
  /** Add starts a new range on the same sheet; extend updates only the last range. The corner replaces all ranges. */
  selectHeader(sheetId: string, header: WorkbookHeaderSelection, extend?: boolean, add?: boolean): Promise<WorkbookCommandOutcome | null>;
  /** Add starts a new range on the same sheet; extend updates only the last range. Add takes precedence when both are true. */
  selectCell(sheetId: string, cell: {readonly row: number; readonly col: number}, extend?: boolean, add?: boolean): Promise<WorkbookCommandOutcome | null>;
  selectSheetObject(objectId: string | null): boolean;
  select(sheetId: string, selection: Immutable<SelectionState>): void;
  navigate(direction: WorkbookNavigationDirection, extend?: boolean): void;
  tab(backwards?: boolean): Promise<WorkbookCommandOutcome | null>;
  selectCellsByKind(kind: WorkbookSpecialCellKind, options?: WorkbookSpecialCellOptions): {readonly ok: true} | {readonly ok: false; readonly code: "noMatchingCells" | "calculationLimit"};
  selectVisibleCells(): {readonly ok: true} | {readonly ok: false; readonly code: "noMatchingCells" | "calculationLimit"};
  selectEntire(axis: "rows" | "columns"): void;
  selectAll(): {readonly ok: true; readonly target: "region" | "sheet"} | {readonly ok: false; readonly code: "calculationLimit" | "editing"};
  selectCurrentRegion(): WorkbookReferenceInputResult;
  goToLastCell(): WorkbookReferenceInputResult | {readonly ok: false; readonly code: "noUsedCell"};
  replaceAndFindNext(options: WorkbookSessionReplaceOptions, match?: Pick<WorkbookFindMatch, "sheetId" | "row" | "col">): Promise<WorkbookReplaceAndFindResult>;
  replaceMatch(match: Pick<WorkbookFindMatch, "sheetId" | "row" | "col">, options: WorkbookSessionReplaceOptions): Promise<WorkbookReplaceAndFindResult>;
  replaceNext(options: WorkbookSessionReplaceOptions): Promise<WorkbookReplaceResult>;
  replaceAll(options: WorkbookSessionReplaceOptions): Promise<WorkbookReplaceAllResult>;
  findAll(options: WorkbookSessionFindOptions): WorkbookFindAllResult;
  findNext(options: WorkbookSessionFindOptions): WorkbookFindNextResult;
  selectFindMatch(match: Pick<WorkbookFindMatch, "sheetId" | "row" | "col">): boolean;
  goTo(input: string): WorkbookReferenceInputResult;
  dispatchNamedRangeCommand(command: NamedRangeCommand, expectedRevision?: number): Promise<WorkbookNamedRangeCommandResult>;
  commitNameBoxValue(value: string): Promise<WorkbookNameBoxCommitResult>;
  execute(command: WorkbookSessionCommand): Promise<WorkbookCommandOutcome>;
  undo(): Promise<WorkbookCommandOutcome | null>;
  redo(): Promise<WorkbookCommandOutcome | null>;
  clearHistory(): Promise<void>;
  subscribe(listener: (snapshot: WorkbookSessionSnapshot) => void): () => void;
  dispose(): void;
  cancelPendingCommands(): boolean;
  cancelHeaderAutoFit(): void;
  autoFitHeader(axis: "row" | "column", index: number, measure: WorkbookHeaderAutoFitResolver): Promise<WorkbookCommandOutcome>;
  attachRowHeightResolver(resolver: WorkbookRowHeightResolver): () => void;
  refreshRowHeights(): WorkbookCommandSubmission;
}

/** Replacement session root. Runtime mutation authority never escapes this root;
 * all commands and history requests pass through one submission order. */
export function createWorkbookSession(options: WorkbookRuntimeOptions, onListenerError: (error: unknown) => void, initialNavigation?: unknown): WorkbookSession {
  return sessionRoot(createWorkbookRuntime(options, onListenerError), onListenerError, initialNavigation);
}

export type WorkbookSessionLoadOutcome = {readonly status: "loaded"; readonly session: WorkbookSession} | CommandRejection;
export function loadWorkbookSession(document: unknown, options: WorkbookLoadOptions,
  onListenerError: (error: unknown) => void, initialNavigation?: unknown): WorkbookSessionLoadOutcome {
  const loaded = loadWorkbookRuntime(document, options, onListenerError);
  return loaded.status === "rejected" ? loaded : Object.freeze({status: "loaded", session: sessionRoot(loaded.runtime, onListenerError, initialNavigation)});
}

/** Transfer a complete load into a fresh session and local history. Semantic
 * options remain those captured by the runtime's one-use preparation. */
export function loadPreparedWorkbookSession(prepared: PreparedWorkbookLoad, mechanics: WorkbookLoadMechanics,
  onListenerError: (error: unknown) => void, initialNavigation?: unknown): WorkbookSessionLoadOutcome {
  const loaded = loadPreparedWorkbookRuntime(prepared, mechanics, onListenerError);
  if (loaded.status === "rejected") return loaded;
  try {return Object.freeze({status: "loaded", session: sessionRoot(loaded.runtime, onListenerError, initialNavigation)});}
  catch (error) {loaded.runtime.dispose(); throw error;}
}

function sessionRoot(runtime: WorkbookRuntime, onListenerError: (error: unknown) => void, initialNavigation?: unknown): WorkbookSession {
  // Runtime-issued identities associate each publication with its captured intent,
  // including background commands that finish after a later foreground command.
  // Presentation-only publications preserve revision-pinned semantic drafts.
  // Any ordinary command or restoration ends this uninterrupted sequence.
  let transparentRevisionBase: number | undefined;
  function rebaseTransparentRevision<T extends {readonly expectedRevision?: number}>(command: T): T {
    const revision = runtime.snapshot().revision, expected = command.expectedRevision;
    return transparentRevisionBase !== undefined && Number.isSafeInteger(expected) && expected! >= transparentRevisionBase && expected! < revision
      ? {...command, expectedRevision: revision} : command;
  }
  type EditDraft = {readonly baseRevision: number; readonly view: WorkbookEditReadModel};
  type EditCompletion = {draft: EditDraft; epoch: number; target?: WorkbookSessionSelection; focus?: WorkbookSelectionFocus};
  type RelativeFormat = Extract<WorkbookSessionCommand, {kind: "session.toggleTextStyle" | "session.stepDecimalPlaces" | "session.stepFontSize"}>;
  type ReplacementTarget = Pick<WorkbookFindMatch, "sheetId" | "row" | "col">;
  type ReplaceOne = {options: WorkbookReplacementOptions; target?: ReplacementTarget; start: ReplacementTarget; epoch: number; edit: EditDraft | null; advance?: boolean};
  type Submission = {command: WorkbookCommand; autoFitEpoch?: number; autoFitRequest?: number; formatPainterEpoch?: number; detailsClipboardEpoch?: number; tableStructureEdit?: {command: WorkbookTableColumnCommand | WorkbookTableRowCommand; epoch: number}; duplicateRemovalEpoch?: number; duplicateRemovalClipboardEpoch?: number; namedRangeCommand?: boolean; outline?: {sheetId: string; selection: Immutable<SelectionState>; command: WorkbookOutlineCommand; epoch: number}; axisVisibility?: {sheetId: string; selection: Immutable<SelectionState>; command: WorkbookAxisVisibilityCommand; epoch: number}; structuralSelection?: {sheetId: string; selection: Immutable<SelectionState>; command: WorkbookSpliceSelectionCommand | WorkbookCellShiftSelectionCommand; epoch: number; clipboardEpoch: number}; pasteSpecial?: {source: WorkbookClipboardSource; sheetId: string; selection: Immutable<SelectionState>; options: WorkbookPasteSpecialOptions; epoch: number}; autofill?: {command: WorkbookAutofillCommand; epoch: number}; printSettings?: {command: WorkbookPrintSettingsCommand; epoch: number}; hyperlink?: {command: WorkbookHyperlinkCommand; epoch: number}; protection?: {command: WorkbookProtectionCommand; epoch: number}; note?: {command: WorkbookNoteCommand; epoch: number}; slicerSelection?: WorkbookSlicerSelectionCommand; slicerAnchor?: WorkbookSlicerAnchorCommand; slicerEditor?: WorkbookSlicerEditorCommand; timelineRange?: WorkbookTimelineRangeCommand; pivotChartConversion?: WorkbookPivotChartConversionCommand; pivotEditorEpoch?: number; pivotInsertion?: {sourceSheetId: string; epoch: number}; pivotEditor?: WorkbookPivotEditorCommand; chartCategoryColor?: WorkbookChartCategoryColorCommand; chartType?: WorkbookChartTypeCommand; chartSeriesEdit?: WorkbookChartSeriesEditCommand; chartSeriesPresentation?: WorkbookChartSeriesPresentationCommand; chartSource?: WorkbookChartSourceCommand; chartPresentation?: WorkbookChartPresentationCommand; imageAnchor?: WorkbookImageAnchorCommand; chartAnchor?: WorkbookChartAnchorCommand; pasteClipboard?: {selection?: Immutable<SelectionState>; insertShift?: "down" | "right"; source: WorkbookClipboardSource; sheetId: string; start: {row: number; col: number}; epoch: number; retainForSpecialAtClipboardEpoch?: number}; tableFilter?: WorkbookTableFilterCommand; rangeFilter?: WorkbookRangeFilterCommand; tableResize?: WorkbookTableResizeCommand; tableResizeEpoch?: number; pasteText?: {text: string; sheetId: string; start: {row: number; col: number}; epoch: number; clipboardEpoch: number}; checkbox?: WorkbookCheckboxCommand; checkboxEpoch?: number; validationList?: WorkbookValidationListCommand; selectionCompletion?: {target: WorkbookSessionSelection; epoch: number}; expectedRevision?: number; relativeFormat?: RelativeFormat & {readonly cell: {readonly row: number; readonly col: number}};
    zoomStep?: {readonly delta: -1 | 1};
    textToColumns?: {command: WorkbookTextToColumnsCommand; epoch: number; clipboardEpoch: number};
    clipboardDismissalEpoch?: number; importedRowsClipboardEpoch?: number; selectCreatedObjectAtEpoch?: number; activateCreatedSheetAtEpoch?: number; editAtSheetCreation?: EditDraft | null; editCompletion?: EditCompletion; defineNewName?: boolean; nameBoxClipboardEpoch?: number; selectCreatedTableAtEpoch?: number; replaceAll?: WorkbookReplacementOptions; replaceOne?: ReplaceOne; formulaFunctions?: WorkbookFormulaFunctionPacks};
  type ReplacementCompletion = {match: WorkbookFindMatch; intent: Immutable<ReplaceOne>; nextMatch?: WorkbookFindMatch; selectionMatch?: WorkbookFindMatch};
  const inFlight = new Map<WorkbookCommandIdentity, {submission: Immutable<Submission>; replacement: ReplacementCompletion | null}>();
  const owner = new WorkbookCommandOwner<Submission, WorkbookHistoryChange, WorkbookCommandOutcome & {readonly replacementCount?: number; readonly replacementMatch?: WorkbookFindMatch; readonly nextReplacementMatch?: WorkbookFindMatch}>({
    // The coordinate changes of every history entry (row-height refreshes included), recorded before the timeline,
    // which composes refreshes into its entries ahead of this session's own listener. A history refresh moves nothing.
    subscribe: listener => runtime.subscribe(commit => {
      if (commit.origin.kind !== "restore" && !historyStructure.has(commit.history)) historyStructure.set(commit.history, commit.structure);
      if (commit.historyRefresh) historyStructure.set(commit.historyRefresh, []);
      listener(commit);
    }),
    restore: (change, direction) => runtime.restoreWithHistoryRefresh(change, direction),
    composeHistory: steps => {
      const composed = runtime.composeHistory(steps);
      if (!composed) return null;
      const checkpoints = steps.flatMap(step => {
        const entry = selectionHistory.get(step.change);
        return entry ? [step.direction === "redo" ? entry : {before: entry.after, after: entry.before}] : [];
      });
      // The composed coordinate change, for trackers no checkpoint knows: unknown unless every step's is known.
      const structures = steps.map(step => {
        const structure = historyStructure.get(step.change);
        return structure && (step.direction === "redo" ? structure : invertWorkbookStructuralChanges(structure));
      });
      if (structures.every(Boolean)) historyStructure.set(composed, structures.flatMap(item => item!));
      if (checkpoints.length) selectionHistory.set(composed, {before: checkpoints[0].before, after: checkpoints[checkpoints.length - 1].after});
      return composed;
    },
    execute: async submission => {
      submission = rebaseTransparentRevision(submission);
      if (submission.autoFitEpoch !== undefined && (disposed || editing || submission.autoFitEpoch !== navigationEpoch || submission.autoFitRequest !== autoFitRequest || !!snapshot.formatPainter)) return {status: "unchanged", snapshot: runtime.snapshot()};
      if (submission.formulaFunctions) return runtime.setFormulaFunctionPacks(submission.formulaFunctions);
      if (validationFeedback && submission.command.kind !== "sheet.setZoom") {validationFeedback = null; publish();}
      let executing: Immutable<Submission> = submission;
      let executingReplacement: ReplacementCompletion | null = null;
      let identity: WorkbookCommandIdentity | undefined;
      try {
        if (submission.duplicateRemovalEpoch !== undefined && editing) return {status: "rejected", code: "editingUnavailable", message: "Finish editing before removing duplicates."};
        if (submission.tableStructureEdit && editing) return {status: "rejected", code: "editingUnavailable", message: "Finish editing before changing table rows or columns."};
        if (submission.namedRangeCommand && editing) return {status: "rejected", code: "editingUnavailable", message: "Finish editing before changing defined names."};
        if (submission.expectedRevision !== undefined && submission.expectedRevision !== runtime.snapshot().revision)
          return {status: "rejected", code: "staleRevision", message: "The workbook changed before this operation could be applied."};
        const submittedCommand = submission.command;
        if (submission.duplicateRemovalEpoch !== undefined && submittedCommand.kind === "table.removeDuplicates") {
          const tables = runtime.snapshot().tables;
          const table = Object.hasOwn(tables, submittedCommand.tableId) ? tables[submittedCommand.tableId] : undefined;
          if (table) {
            const bounds = normalizeBounds(table.range);
            const cells = (bounds.bottomRight.row - bounds.topLeft.row + 1) * (bounds.bottomRight.col - bounds.topLeft.col + 1);
            if (cells > MAX_WORKBOOK_DUPLICATE_CLEANUP_CELLS)
              return {status: "rejected", code: "sourceTooLarge", message: "Duplicate cleanup supports at most 100,000 cells."};
          }
        }
        if (submission.pivotInsertion && (editing || !runtime.snapshot().sheets.some(sheet => sheet.id === submission.pivotInsertion!.sourceSheetId && sheet.visibility === "visible")
          || submittedCommand.kind === "pivot.create" && !runtime.snapshot().sheets.some(sheet => sheet.id === submittedCommand.sheetId && sheet.visibility === "visible")))
          return {status: "rejected", code: "unavailable", message: "Finish editing and choose visible worksheets before creating a PivotTable."};
        const createdObjectSheetId = submittedCommand.kind === "object.duplicate" ? runtime.snapshot().object(submittedCommand.objectId)?.sheetId
          : submittedCommand.kind === "chart.create" || submittedCommand.kind === "slicer.create" ? submittedCommand.definition.sheetId : undefined;
        if (submission.selectCreatedObjectAtEpoch !== undefined && (editing
          || !runtime.snapshot().sheets.some(sheet => sheet.id === createdObjectSheetId && sheet.visibility === "visible")))
          return {status: "rejected", code: "unavailable", message: "Finish editing and choose a visible worksheet before inserting a sheet object."};
        if (submission.defineNewName && (submittedCommand.kind === "name.setRange" || submittedCommand.kind === "name.setPivotResult")
          && Object.hasOwn(runtime.snapshot().namedRanges, getNamedRangeStorageKey(submittedCommand.name, submittedCommand.scope)))
          return {status: "rejected", code: "nameAlreadyExists", message: "A name created earlier in the command queue already uses this spelling."};
        if (submittedCommand.kind === "sheet.duplicate" && submission.activateCreatedSheetAtEpoch !== undefined
          && runtime.snapshot().sheets.find(sheet => sheet.id === submittedCommand.sheetId)?.visibility === "hidden")
          return {status: "rejected", code: "hiddenSheet", message: "A hidden worksheet cannot be copied from the sheet tabs."};
        if (submittedCommand.kind === "table.create" && submission.selectCreatedTableAtEpoch !== undefined
          && runtime.snapshot().sheets.find(sheet => sheet.id === submittedCommand.sheetId)?.visibility === "hidden")
          return {status: "rejected", code: "unknownSheet", message: "A table dialog requires a visible target worksheet."};
        let command = submittedCommand, replacementCount: number | undefined;
        if (submission.textToColumns) {
          const prepared = prepareWorkbookTextToColumns(session.snapshot(), rebaseTransparentRevision(submission.textToColumns.command));
          if (prepared.status === "rejected") return prepared;
          command = prepared.operation;
          executing = {...submission, selectionCompletion: {target: prepared.target, epoch: submission.textToColumns.epoch}};
        }
        if (submission.importedRowsClipboardEpoch !== undefined && command.kind === "sheet.createFromRows") {
          if (editing) return {status: "rejected", code: "editingUnavailable", message: "Finish editing before importing rows."};
          if (typeof command.name !== "string") return {status: "rejected", code: "invalidSheetName", message: "Expected a worksheet name."};
          command = {...command, name: getWorkbookImportedSheetName(runtime.snapshot(), command.name)};
        }
        if (submission.pivotEditor) {
          const prepared = prepareWorkbookPivotEditor(session.snapshot(), rebaseTransparentRevision(submission.pivotEditor));
          if (prepared.status === "rejected") return prepared;
          command = prepared.command;
          if (command.kind === "pivot.duplicate" && submission.pivotEditorEpoch !== undefined)
            executing = {...submission, pivotInsertion: {sourceSheetId: submission.pivotEditor.sheetId, epoch: submission.pivotEditorEpoch}};
          if (command.kind === "pivot.setPlacements" && submission.pivotEditorEpoch !== undefined) {
            const target = command.updates[0]!;
            executing = {...submission, selectionCompletion: {epoch: submission.pivotEditorEpoch,
              target: {activeSheetId: target.sheetId, selection: createSelection(target.anchor)}}};
          }
        }
        if (submission.slicerSelection) {
          const prepared = prepareWorkbookSlicerSelection(session.snapshot(), rebaseTransparentRevision(submission.slicerSelection));
          if (prepared.status === "rejected") return prepared;
          command = prepared.command;
        }
        if (submission.pivotChartConversion) {
          const prepared = prepareWorkbookPivotChartConversion(session.snapshot(), rebaseTransparentRevision(submission.pivotChartConversion));
          if (prepared.status === "rejected") return prepared;
          command = prepared.command as WorkbookCommand;
        }
        if (submission.timelineRange) {
          const prepared = prepareWorkbookTimelineRange(session.snapshot(), rebaseTransparentRevision(submission.timelineRange));
          if (prepared.status === "rejected") return prepared;
          command = prepared.command;
        }
        if (submission.slicerEditor) {
          const prepared = prepareWorkbookSlicerEditor(session.snapshot(), rebaseTransparentRevision(submission.slicerEditor));
          if (prepared.status === "rejected") return prepared;
          if (prepared.status === "unchanged") return {status: "unchanged", snapshot: runtime.snapshot()};
          command = prepared.command;
        }
        if (submission.slicerAnchor) {
          if (editing) return {status: "rejected", code: "editing", message: "Finish cell editing before moving a slicer."};
          const prepared = prepareWorkbookSlicerAnchor(runtime.snapshot(), rebaseTransparentRevision(submission.slicerAnchor));
          if (prepared.status === "rejected") return prepared;
          command = prepared.command;
        }
        if (submission.chartCategoryColor) {
          if (editing) return {status: "rejected", code: "editing", message: "Finish cell editing before editing a chart."};
          const prepared = prepareWorkbookChartCategoryColor(runtime.snapshot(), rebaseTransparentRevision(submission.chartCategoryColor));
          if (prepared.status === "rejected") return prepared;
          command = prepared.command as WorkbookCommand;
        }
        if (submission.chartType) {
          if (editing) return {status: "rejected", code: "editing", message: "Finish cell editing before editing a chart."};
          const prepared = prepareWorkbookChartType(runtime.snapshot(), rebaseTransparentRevision(submission.chartType));
          if (prepared.status === "rejected") return prepared;
          command = prepared.command as WorkbookCommand;
        }
        if (submission.chartSeriesEdit) {
          if (editing) return {status: "rejected", code: "editing", message: "Finish cell editing before editing a chart."};
          const prepared = prepareWorkbookChartSeriesEdit(runtime.snapshot(), rebaseTransparentRevision(submission.chartSeriesEdit));
          if (prepared.status === "rejected") return prepared;
          if (prepared.status === "unchanged") return {status: "unchanged", snapshot: runtime.snapshot()};
          command = prepared.command as WorkbookCommand;
        }
        if (submission.chartSeriesPresentation) {
          if (editing) return {status: "rejected", code: "editing", message: "Finish cell editing before editing a chart."};
          const prepared = prepareWorkbookChartSeriesPresentation(runtime.snapshot(), rebaseTransparentRevision(submission.chartSeriesPresentation));
          if (prepared.status === "rejected") return prepared;
          if (prepared.status === "unchanged") return {status: "unchanged", snapshot: runtime.snapshot()};
          command = prepared.command as WorkbookCommand;
        }
        if (submission.chartSource) {
          if (editing) return {status: "rejected", code: "editing", message: "Finish cell editing before editing a chart."};
          const prepared = prepareWorkbookChartSource(runtime.snapshot(), rebaseTransparentRevision(submission.chartSource));
          if (prepared.status === "rejected") return prepared;
          // Runtime admission owns the immutable authored source and series data.
          command = prepared.command as WorkbookCommand;
        }
        if (submission.chartPresentation) {
          if (editing) return {status: "rejected", code: "editing", message: "Finish cell editing before editing a chart."};
          const prepared = prepareWorkbookChartPresentation(runtime.snapshot(), rebaseTransparentRevision(submission.chartPresentation));
          if (prepared.status === "rejected") return prepared;
          command = prepared.command as WorkbookCommand;
        }
        if (submission.imageAnchor) {
          if (editing) return {status: "rejected", code: "editing", message: "Finish editing before moving an image."};
          const prepared = prepareWorkbookImageAnchor(runtime.snapshot(), rebaseTransparentRevision(submission.imageAnchor));
          if (prepared.status === "rejected") return prepared;
          // Runtime command admission owns its input; it never mutates the
          // captured image data retained by this placement-only command.
          command = prepared.command as WorkbookCommand;
        }
        if (submission.chartAnchor) {
          if (editing) return {status: "rejected", code: "editing", message: "Finish editing before moving a chart."};
          const prepared = prepareWorkbookChartAnchor(runtime.snapshot(), rebaseTransparentRevision(submission.chartAnchor));
          if (prepared.status === "rejected") return prepared;
          // Runtime command admission owns its input; it never mutates the
          // captured chart arrays retained by this placement-only command.
          command = prepared.command as WorkbookCommand;
        }
        if (submission.tableResize) {
          const prepared = prepareWorkbookTableResizeCommand(runtime.snapshot(), rebaseTransparentRevision(submission.tableResize));
          if (prepared.status === "rejected") return prepared;
          command = prepared.command;
          const table = runtime.snapshot().tables[submission.tableResize.tableId];
          const start = normalizeBounds(table.range).topLeft;
          executing = {...submission, selectionCompletion: {epoch: submission.tableResizeEpoch!, target: {
            activeSheetId: table.sheetId,
            selection: {activeCell: start, ranges: [{start, end: submission.tableResize.end}]},
          }}};
        }
        if (submission.rangeFilter) {
          const prepared = prepareWorkbookRangeFilterCommand(runtime.snapshot(), rebaseTransparentRevision(submission.rangeFilter));
          if (prepared.status === "rejected") return prepared;
          command = prepared.command;
        }
        if (submission.tableFilter) {
          const prepared = prepareWorkbookTableFilterCommand(runtime.snapshot(), submission.tableFilter);
          if (prepared.status === "rejected") return prepared;
          command = prepared.command;
        }
        if (submission.outline) {
          const intent = submission.outline;
          const prepared = prepareWorkbookOutline(runtime.snapshot(), intent.sheetId, intent.selection, intent.command);
          if (prepared.status === "rejected") return prepared;
          command = prepared.command;
        }
        if (submission.axisVisibility) {
          const intent = submission.axisVisibility;
          const prepared = prepareWorkbookAxisVisibility(runtime.snapshot(), intent.sheetId, intent.selection, intent.command);
          if (prepared.status === "rejected") return prepared;
          command = prepared.command;
        }
        if (submission.structuralSelection) {
          const intent = submission.structuralSelection;
          const prepared = intent.command.kind === "session.shiftSelectionCells"
            ? prepareWorkbookCellShiftSelection(runtime.snapshot(), intent.sheetId, intent.selection, intent.command)
            : prepareWorkbookSpliceSelection(runtime.snapshot(), intent.sheetId, intent.selection, intent.command);
          if (prepared.status === "rejected") return prepared;
          command = prepared.command;
          executing = {...submission, selectionCompletion: {target: prepared.target, epoch: intent.epoch}};
        }
        if (submission.pasteSpecial) {
          const intent = submission.pasteSpecial;
          const prepared = prepareWorkbookPasteSpecial(runtime.snapshot(), intent.source, intent.sheetId, intent.selection, intent.options);
          if (prepared.status === "rejected") return prepared;
          command = prepared.command;
          executing = {...submission, selectionCompletion: {target: prepared.target, epoch: intent.epoch}};
        }
        if (submission.pasteClipboard) {
          const intent = submission.pasteClipboard;
          const prepared = prepareWorkbookClipboardPaste(runtime.snapshot(), intent.source, intent.sheetId, intent.start, intent.insertShift, intent.selection, transparentRevisionBase ?? runtime.snapshot().revision);
          if (prepared.status === "rejected") return prepared;
          command = prepared.command;
          executing = {...submission, selectionCompletion: {target: prepared.target, epoch: intent.epoch}};
        }
        if (submission.pasteText) {
          const intent = submission.pasteText;
          const prepared = prepareWorkbookTextPaste(runtime.snapshot(), intent.sheetId, intent.start, intent.text);
          if (prepared.status === "rejected") return prepared;
          if (prepared.status === "empty") return {status: "unchanged", snapshot: runtime.snapshot()};
          command = prepared.command;
          executing = {...submission, selectionCompletion: {target: prepared.target, epoch: intent.epoch}};
        }
        if (submission.autofill) {
          if (submission.autofill.epoch !== navigationEpoch) return {status: "rejected", code: "selectionChanged", message: "The autofill selection changed."};
          const prepared = prepareWorkbookAutofill(snapshot, rebaseTransparentRevision(submission.autofill.command));
          if (prepared.status === "rejected") return prepared;
          command = prepared.command;
          executing = {...submission, selectionCompletion: {target: prepared.target, epoch: submission.autofill.epoch}};
        }
        if (submission.printSettings) {
          if (submission.printSettings.epoch !== navigationEpoch) return {status: "rejected", code: "selectionChanged", message: "The print selection changed."};
          const prepared = prepareWorkbookPrintSettings(snapshot, rebaseTransparentRevision(submission.printSettings.command));
          if (prepared.status === "rejected") return prepared;
          command = prepared.command;
        }
        if (submission.protection) {
          if (submission.protection.epoch !== navigationEpoch) return {status:"rejected",code:"selectionChanged",message:"The protection selection changed."};
          const prepared = prepareWorkbookProtection(snapshot,rebaseTransparentRevision(submission.protection.command));
          if (prepared.status === "rejected") return prepared;
          command = prepared.command;
        }
        if (submission.note) {
          if (submission.note.epoch !== navigationEpoch) return {status:"rejected",code:"notActiveCell",message:"The note selection changed."};
          const prepared = prepareWorkbookNote(snapshot,rebaseTransparentRevision(submission.note.command));
          if (prepared.status === "rejected") return prepared;
          command = prepared.command;
        }
        if (submission.hyperlink) {
          if (submission.hyperlink.epoch !== navigationEpoch) return {status: "rejected", code: "notActiveCell", message: "The hyperlink selection changed."};
          const prepared = prepareWorkbookHyperlink(snapshot, rebaseTransparentRevision(submission.hyperlink.command));
          if (prepared.status === "rejected") return prepared;
          command = prepared.command;
        }
        if (submission.validationList) {
          if (editing) return {status: "rejected", code: "editing", message: "Finish editing before selecting a validation value."};
          const prepared = prepareWorkbookValidationListCommand(runtime.snapshot(), submission.validationList);
          if (prepared.status === "rejected") return prepared;
          command = prepared.command;
        }
        if (submission.checkbox) {
          const intent = submission.checkbox;
          const checkbox = getWorkbookCheckboxReadModel(runtime.snapshot(), intent.sheetId, intent.coord);
          if (!checkbox || checkbox.state === "invalid" || checkbox.ruleId !== intent.ruleId)
            return {status: "rejected", code: "notCheckbox", message: "The target no longer contains this checkbox."};
          command = {kind: "cells.write", sheetId: intent.sheetId,
            writes: [{...checkbox.coord, input: checkbox.state === "checked" ? "FALSE" : "TRUE"}]};
          if (runtime.snapshot().sheet(intent.sheetId).visibility === "visible") executing = {...submission, selectionCompletion: {epoch: submission.checkboxEpoch!, target: {
            activeSheetId: intent.sheetId, selection: createSelection(checkbox.coord)}}};
        }
        if (submission.replaceAll || submission.replaceOne) {
          const options = submission.replaceAll ?? submission.replaceOne!.options;
          if (options.query === "") return {status: "rejected", code: "empty", message: "Enter search text."};
          const workbook = runtime.snapshot();
          let replacements;
          try {
            if (submission.replaceOne) {
              const intent = submission.replaceOne;
              let target = intent.target;
              if (!target) {
                if (!workbook.sheets.some(sheet => sheet.id === intent.start.sheetId && sheet.visibility === "visible"))
                  return {status: "rejected", code: "noMatch", message: "The search worksheet is no longer available."};
                const choice = readReplacementChoice(workbook, intent.start, options);
                if (!choice.nextMatch) return missingReplacement(choice.protectedMatch);
                target = choice.nextMatch;
              }
              const sheet = workbook.sheets.find(sheet => sheet.id === target?.sheetId && sheet.visibility === "visible");
              if (!target || !sheet || !Number.isSafeInteger(target.row) || !Number.isSafeInteger(target.col)
                || target.row < 0 || target.col < 0 || target.row >= sheet.rows || target.col >= sheet.columns)
                return {status: "rejected", code: "noMatch", message: "The replacement target is no longer available."};
              const cell = {row: target.row, col: target.col};
              if (intent.target) {
                const saved = workbook.findCells({...options, sheetId: target.sheetId, within: "sheet", lookIn: "formulas",
                  range: {start: cell, end: cell}})[0];
                if (saved && workbook.findMatchReplaceBlock(saved)) {
                  const choice = readReplacementChoice(workbook, saved, {...options, sheetId: saved.sheetId});
                  if (!choice.nextMatch) return missingReplacement(choice.protectedMatch);
                  executingReplacement = {match: saved, intent, selectionMatch: choice.nextMatch};
                  if (completeReplacementSelection(workbook, executingReplacement)) publish();
                  return {status: "unchanged", snapshot: workbook, replacementCount: 0,
                    replacementMatch: saved, nextReplacementMatch: executingReplacement.nextMatch};
                }
              }
              replacements = workbook.findReplacements({...options, sheetId: target.sheetId, within: "sheet",
                range: {start: cell, end: cell}, replaceAllOccurrences: false});
              if (replacements[0]) executingReplacement = {match: replacements[0].match, intent};
            } else replacements = workbook.findReplacements(options);
          }
          catch (error) {
            if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
            throw error;
          }
          if (!replacements.length) return {status: "rejected", code: "noMatch", message: "No matching cells."};
          replacementCount = 0;
          const groups = new Map<string, {row: number; col: number; input: string}[]>();
          for (const replacement of replacements) {
            if (!replacement.count) continue;
            replacementCount += replacement.count;
            const writes = groups.get(replacement.match.sheetId) ?? [];
            writes.push({row: replacement.match.row, col: replacement.match.col, input: replacement.input});
            groups.set(replacement.match.sheetId, writes);
          }
          if (!replacementCount) {
            if (completeReplacementSelection(workbook, executingReplacement)) publish();
            return {status: "unchanged", snapshot: workbook, replacementCount: 0, replacementMatch: executingReplacement?.match, nextReplacementMatch: executingReplacement?.nextMatch};
          }
          command = prepareWorkbookReplacementCommands(workbook, groups);
        }
        if (command.kind === "cells.formatRanges" && submission.relativeFormat) {
          const intent = submission.relativeFormat;
          if (intent.kind === "session.toggleTextStyle" ? !["bold", "italic", "underline", "strikethrough"].includes(intent.style)
            : intent.delta !== -1 && intent.delta !== 1)
            return {status: "rejected", code: "invalidFormattingIntent", message: "Invalid relative formatting operation."};
          const workbook = runtime.snapshot(), sheetId = command.sheetId;
          const sheet = workbook.sheets.find(sheet => sheet.id === sheetId);
          if (sheet && intent.cell.row < sheet.rows && intent.cell.col < sheet.columns) {
            const anchor = resolveMergeAnchor(workbook.sheet(sheetId), intent.cell);
            const format = workbook.authoredFormat(sheetId, anchor);
            command = {...command, format: intent.kind === "session.toggleTextStyle" ? {[intent.style]: !format?.[intent.style]}
              : intent.kind === "session.stepFontSize" ? {fontSize: stepWorkbookFontSize(format?.fontSize, intent.delta)}
              : {displayFormat: stepDisplayFormatFractionDigits(format?.displayFormat, intent.delta)}};
          }
        }
        if (command.kind === "sheet.setZoom" && submission.zoomStep !== undefined) {
          const {delta} = submission.zoomStep;
          if (delta !== -1 && delta !== 1)
            return {status: "rejected", code: "invalidZoomStep", message: "Expected a zoom step of -1 or 1."};
          const workbook = runtime.snapshot();
          const sheetId = command.sheetId;
          if (workbook.sheets.some(sheet => sheet.id === sheetId))
            command = {...command, zoom: normalizeWorksheetZoom(workbook.sheet(command.sheetId).zoom + delta * WORKSHEET_ZOOM_STEP)};
        }
        const ticket = runtime.submit(command);
        identity = ticket.identity;
        inFlight.set(identity, {submission: executing, replacement: executingReplacement});
        const outcome = await ticket.result;
        if (outcome.status !== "committed") {
          const editChanged = completeEdit(submission.editCompletion, outcome.status === "rejected" ? outcome.code : undefined,
            outcome.status === "unchanged");
          const replacementChanged = outcome.status === "unchanged" && completeReplacementSelection(runtime.snapshot(), executingReplacement);
          const completion = executing?.selectionCompletion;
          const pasteSelectionChanged = (submission.pasteText || submission.pasteClipboard || submission.pasteSpecial || submission.autofill || submission.textToColumns) && outcome.status === "unchanged" && completion
            && completion.epoch === navigationEpoch && !editing
            && (!submission.autofill || JSON.stringify(selection.selection) !== JSON.stringify(completion.target.selection));
          if (pasteSelectionChanged) {
            const target = completion.target, next = (executing?.pasteClipboard?.source.readModel.axis || executing?.pasteSpecial?.source.readModel.axis)
              ? completeWorkbookClipboardSelection(runtime.snapshot(), target.activeSheetId, target.selection)
              : target.selection;
            selection = selectWorkbookSessionRange(runtime.snapshot().sheets, target.activeSheetId, next);
            memory = ownData({...memory, [selection.activeSheetId]: selection.selection});
          }
          let duplicateSelectionChanged = false;
          if (outcome.status === "unchanged" && submission.duplicateRemovalEpoch === navigationEpoch && !editing) {
            const result = outcome.duplicateRemovals?.[0];
            if (result && runtime.snapshot().sheets.find(sheet => sheet.id === result.sheetId)?.visibility === "visible") {
              const next = selectWorkbookSessionRange(runtime.snapshot().sheets, result.sheetId, {activeCell: result.range.start, ranges: [result.range]});
              duplicateSelectionChanged = JSON.stringify(selection) !== JSON.stringify(next);
              selection = next;
              if (submission.duplicateRemovalClipboardEpoch === clipboardEpoch) {
                duplicateSelectionChanged ||= clipboard !== null || retainedPasteSpecialSource !== undefined;
                clipboardEpoch++; clipboard = null; retainedPasteSpecialSource = undefined;
              }
              memory = ownData({...memory, [selection.activeSheetId]: selection.selection});
            }
          }
          const clipboardChanged = outcome.status === "unchanged" && completeClipboardPaste(submission);
          if (outcome.status === "unchanged" && submission.textToColumns?.clipboardEpoch === clipboardEpoch) {
            clipboardEpoch++; clipboard = null; retainedPasteSpecialSource = undefined;
          }
          if (editChanged || replacementChanged || pasteSelectionChanged || clipboardChanged || duplicateSelectionChanged) publish();
        }
        const feedback = createWorkbookValidationFeedback(outcome, feedbackSequence + 1);
        if (feedback && !disposed) {feedbackSequence++; validationFeedback = feedback; publish();}
        return replacementCount === undefined ? outcome : {...outcome, replacementCount, replacementMatch: executingReplacement?.match, nextReplacementMatch: executingReplacement?.nextMatch};
      }
      finally {if (identity) inFlight.delete(identity);}
    },
  }, onListenerError);
  let {selection, memory} = initializeWorkbookNavigation(runtime.snapshot().sheets, initialNavigation);
  let editing: Immutable<EditDraft> | null = null;
  let clipboard: {source: WorkbookClipboardSource; readModel: WorkbookClipboardReadModel} | null = null;
  // undefined follows the local capture; null suppresses a stale local source after plain-text paste.
  let retainedPasteSpecialSource: WorkbookClipboardSource | null | undefined = undefined;
  let clipboardEpoch = 0, clipboardOverlayVisible = false;
  let formatPainter: WorkbookClipboardSource | null = null, formatPainterEpoch = 0;
  let borderStyle = ownData(createBorderStyle());
  let printScope: SpreadsheetPrintScope = "active-sheet";
  let recentGoToTargets: readonly string[] = Object.freeze([]);
  let navigationFocus: { selection: Immutable<SelectionState>; focus: WorkbookSelectionFocus } | null = null;
  let validationFeedback: WorkbookValidationFeedbackReadModel | null = null, feedbackSequence = 0;
  let sheetCommandFeedback: WorkbookSheetCommandFeedbackReadModel | null = null, sheetFeedbackSequence = 0;
  let selectedSheetObjectId: string | null = null;
  let conditionalFormatReference: Immutable<WorkbookConditionalFormatReference> | null = null;
  let chartReference: Immutable<WorkbookChartReferenceHighlightSource> | null = null;
  let referencePick: Immutable<WorkbookReferencePickState> | null = null;
  let cellShiftCheck: {workbook: WorkbookSnapshot; epoch: number; edit: Immutable<EditDraft> | null;
    model: WorkbookCellShiftAvailabilityReadModel; request: Promise<void>} | null = null;
  const pendingSlicerSourceIds = (): readonly string[] => {
    const sources = slicerCommandQueue.pendingSources();
    if (!sources.length) return sources;
    const workbook = runtime.snapshot(), used = new Set<string>();
    try {
      for (const sheet of workbook.sheets) for (const object of workbook.objects(sheet.id))
        if (object.kind === "slicer") used.add(object.slicer.sourceId);
    } catch (error) {
      // A limited object read cannot invalidate a command. Conservatively expose
      // the pending sources so any readable affected slicer still shows busy.
      if (error instanceof CalculationLimitError) return sources;
      throw error;
    }
    return Object.freeze(sources.filter(id => used.has(id)));
  };
  const slicerCommandQueue = new WorkbookSlicerCommandQueue(() => runtime.snapshot(), () => {
    if (disposed) return;
    const next = pendingSlicerSourceIds(), previous = snapshot.pendingSlicerSourceIds;
    if (next.length !== previous.length || next.some((id, index) => id !== previous[index])) publish();
  });
  const slicerCommandFeedback = new WorkbookSlicerCommandFeedback(id => !disposed && runtime.snapshot().object(id)?.kind === "slicer", () => {if (!disposed) publish();});
  let snapshot: WorkbookSessionSnapshot = Object.freeze({historyTransparentRevisionBase: transparentRevisionBase ?? runtime.snapshot().revision, pendingSlicerSourceIds: pendingSlicerSourceIds(), slicerCommandFeedback: slicerCommandFeedback.read(), cellShiftAvailability: null, pendingCommandCount: runtime.pendingCommandCount(), printScope, chartReference, selectedSheetObjectId, validationFeedback, sheetCommandFeedback, conditionalFormatReference, referencePick, editing: null, clipboardOverlayVisible: false, formatPainter: null, clipboard: null, pasteSpecialClipboard: null, selectionFocus: selection.selection.activeCell, borderStyle, recentGoToTargets, workbook: runtime.snapshot(), history: owner.history(), ...selection});
  let disposed = false;
  let navigationEpoch = 0;
  let autoFitRequest = 0;
  const listeners = new Set<(snapshot: WorkbookSessionSnapshot) => void>();
  const notifications: WorkbookSessionSnapshot[] = [];
  let notifying = false;
  const publish = () => {
    slicerCommandFeedback.reconcile();
    if (cellShiftCheck && (cellShiftCheck.workbook !== runtime.snapshot() || cellShiftCheck.epoch !== navigationEpoch || cellShiftCheck.edit !== editing)) cellShiftCheck = null;
    if (selectedSheetObjectId !== null && (editing || runtime.snapshot().object(selectedSheetObjectId)?.sheetId !== selection.activeSheetId)) selectedSheetObjectId = null;
    if (referencePick && !referencePick.moved && !sameWorkbookSessionSelection(referencePick.prior, selection)) referencePick = ownData({...referencePick, moved: true});
    snapshot = Object.freeze({historyTransparentRevisionBase: transparentRevisionBase ?? runtime.snapshot().revision, pendingSlicerSourceIds: pendingSlicerSourceIds(), slicerCommandFeedback: slicerCommandFeedback.read(), cellShiftAvailability: cellShiftCheck?.model ?? null, pendingCommandCount: runtime.pendingCommandCount(), printScope, chartReference, selectedSheetObjectId, validationFeedback, sheetCommandFeedback, conditionalFormatReference, referencePick, clipboardOverlayVisible: clipboard !== null && clipboardOverlayVisible, formatPainter: formatPainter?.readModel ?? null, clipboard: clipboard?.readModel ?? null, pasteSpecialClipboard: retainedPasteSpecialSource === undefined ? clipboard?.readModel ?? null : retainedPasteSpecialSource?.readModel ?? null, selectionFocus: navigationFocus?.selection === selection.selection ? navigationFocus.focus : selection.selection.activeCell, workbook: runtime.snapshot(), history: owner.history(), ...selection, borderStyle, recentGoToTargets, editing: editing?.view ?? null});
    notifications.push(snapshot);
    if (notifying) return;
    notifying = true;
    try {
      while (notifications.length) {
        const event = notifications.shift()!;
        for (const listener of [...listeners]) {
          try { listener(event); }
          catch (error) { try { onListenerError(error); } catch { /* Reporting cannot alter publication. */ } }
        }
      }
    } finally {notifying = false;}
  };
  const completeEdit = (completion: Immutable<EditCompletion> | undefined, rejectionCode?: string, accepted = true) => {
    if (disposed || !completion || editing !== completion.draft) return false;
    if (!accepted) editing = ownData({...completion.draft, view: {...completion.draft.view, status: "editing", rejectionCode}});
    else {
      editing = null;
      if (completion.target && completion.epoch === navigationEpoch) {
        selection = completion.target;
        navigationFocus = completion.focus ? {selection: selection.selection, focus: completion.focus} : null;
        memory = ownData({...memory, [selection.activeSheetId]: selection.selection});
      }
    }
    return true;
  };
  const missingReplacement = (protectedMatch: boolean) => protectedMatch
    ? {status: "rejected" as const, code: "worksheetProtected", message: "Matching cells are locked on a protected sheet."}
    : {status: "rejected" as const, code: "noMatch", message: "No matching cells."};
  const readReplacementChoice = (workbook: WorkbookSnapshot, start: ReplacementTarget, options: WorkbookReplacementOptions) => {
    const {matches, protectedBlocked} = workbook.findReplaceTargets(options);
    return {nextMatch: chooseNextWorkbookFindMatch(workbook.sheets, start, options.searchBy, matches), protectedMatch: protectedBlocked};
  };
  const chooseNextReplacementMatch = (workbook: WorkbookSnapshot, start: ReplacementTarget, options: WorkbookReplacementOptions) =>
    chooseNextWorkbookFindMatch(workbook.sheets, start, options.searchBy, workbook.findReplaceTargets(options).matches);
  const completeReplacementSelection = (workbook: WorkbookSnapshot, executingReplacement: ReplacementCompletion | null) => {
    if (!executingReplacement || executingReplacement.intent.epoch !== navigationEpoch || editing !== executingReplacement.intent.edit) return false;
    let match = executingReplacement.selectionMatch ?? executingReplacement.match;
    if (executingReplacement.selectionMatch) executingReplacement.nextMatch = executingReplacement.selectionMatch;
    if (executingReplacement.intent.advance && !executingReplacement.selectionMatch) {
      const options = executingReplacement.intent.options;
      try {
        const next = chooseNextReplacementMatch(workbook, match, {...options, sheetId: match.sheetId});
        executingReplacement.nextMatch = next;
        if (next) match = next;
      } catch (error) {if (!(error instanceof CalculationLimitError) && !(error instanceof RangeError)) throw error;}
    }
    if (!workbook.sheets.some(sheet => sheet.id === match.sheetId && sheet.visibility === "visible")) return false;
    const sheet = workbook.sheet(match.sheetId), cell = {row: match.row, col: match.col};
    const bounds = expandBoundsToMergedRegions(sheet, {topLeft: cell, bottomRight: cell});
    const next = selectWorkbookSessionRange(workbook.sheets, match.sheetId,
      {activeCell: resolveMergeAnchor(sheet, cell), ranges: [{start: bounds.topLeft, end: bounds.bottomRight}]});
    const changed = !sameWorkbookSessionSelection(selection, next) || editing !== null;
    selection = next; editing = null;
    memory = ownData({...memory, [selection.activeSheetId]: selection.selection});
    return changed;
  };
  type TrackedTarget = {target: WorkbookRangeTargetState | null};
  const trackedTargets = new Set<TrackedTarget>();
  const targetCheckpoint = () => {const map = new WeakMap<TrackedTarget, WorkbookRangeTargetState>(); for (const tracked of trackedTargets) if (tracked.target) map.set(tracked, tracked.target); return map;};
  type SelectionCheckpoint = {selection: WorkbookSessionSelection; memory: WorkbookSelectionMemory; targets?: WeakMap<TrackedTarget, WorkbookRangeTargetState>};
  type StructuralChanges = Parameters<typeof rebaseWorkbookRangeTarget>[1];
  const selectionHistory = new WeakMap<WorkbookHistoryChange, {before: SelectionCheckpoint; after: SelectionCheckpoint}>();
  const historyStructure = new WeakMap<WorkbookHistoryChange, StructuralChanges>();
  const unsubscribeHistory = owner.subscribeHistory(() => {
    // Command history updates before this root's runtime listener. Defer those
    // notifications until workbook, history and selection have all advanced.
    // Explicit history clearing has no workbook publication to wait for.
    if (runtime.snapshot() === snapshot.workbook) publish();
  });
  const unsubscribePending = runtime.subscribePendingCommands(count => {
    if (!disposed && snapshot.pendingCommandCount !== count) publish();
  });
  function completeClipboardPaste(submission: Immutable<Submission> | null) {
    if (submission?.formatPainterEpoch !== undefined && submission.formatPainterEpoch === formatPainterEpoch && formatPainter) {
      formatPainter = null; formatPainterEpoch++; return true;
    }
    const imported = submission?.pasteClipboard;
    if (imported?.retainForSpecialAtClipboardEpoch === clipboardEpoch) {
      retainedPasteSpecialSource = imported.source;
      return true;
    }
    if (submission?.pasteText?.clipboardEpoch === clipboardEpoch) {
      const changed = retainedPasteSpecialSource !== null && Boolean(retainedPasteSpecialSource ?? clipboard);
      retainedPasteSpecialSource = null;
      return changed;
    }
    if (imported?.source.readModel.mode === "copy" && imported.source.readModel === clipboard?.readModel) {
      const changed = retainedPasteSpecialSource !== undefined || clipboardOverlayVisible;
      clipboardOverlayVisible = false;
      retainedPasteSpecialSource = undefined;
      return changed;
    }
    const special = submission?.pasteSpecial?.source;
    if (special && special.readModel === clipboard?.readModel && special.readModel.mode === "cut") {
      const readModel = ownData({...special.readModel, mode: "copy" as const});
      clipboard = {readModel, source: Object.freeze({readModel, captures: special.captures})};
      return true;
    }
    const model = submission?.pasteClipboard?.source.readModel;
    if (model?.mode !== "cut" || clipboard?.readModel !== model) return false;
    clipboard = null; retainedPasteSpecialSource = undefined;
    return true;
  }
  const unsubscribeWorkbook = runtime.subscribe(commit => {
    if (commit.historyTransparent) {
      transparentRevisionBase ??= commit.before.revision;
      pivotCommandQueue.acceptHistoryTransparentCommit(commit);
      slicerCommandQueue.acceptHistoryTransparentCommit(commit);
      if (editing?.view.status === "editing" && editing.baseRevision === commit.before.revision)
        editing = ownData({...editing, baseRevision: commit.after.revision});
      publish(); return;
    }
    transparentRevisionBase = undefined;
    const intent = commit.origin.kind === "command" && commit.origin.identity ? inFlight.get(commit.origin.identity) : undefined;
    const executing = intent?.submission ?? null;
    const executingReplacement = intent?.replacement ?? null;
    if (executing && commit.origin.kind === "command") {
      const feedback = getWorkbookSheetCommandFeedback(executing.command, commit, sheetFeedbackSequence + 1);
      if (feedback) {sheetFeedbackSequence++; sheetCommandFeedback = feedback;}
    }
    validationFeedback = null;
    if (commit.origin.kind === "command") completeClipboardPaste(executing);
    const before = {selection, memory, targets: targetCheckpoint()};
    if (commit.origin.kind === "restore") {
      const entry = selectionHistory.get(commit.origin.change);
      if (entry) ({selection, memory} = commit.origin.direction === "undo" ? entry.before : entry.after);
    }
    if (commit.origin.kind === "command") memory = rebaseWorkbookSelectionMemory(commit.before.sheets, memory, commit.structure);
    for (const tracked of trackedTargets) {
      if (!tracked.target) continue;
      let changes: StructuralChanges = commit.origin.kind === "command" ? commit.structure : [];
      if (commit.origin.kind === "restore") {
        const undo = commit.origin.direction === "undo", entry = selectionHistory.get(commit.origin.change);
        const known = entry && (undo ? entry.before : entry.after).targets;
        // A target the history checkpoint knows returns to its recorded state; a later one is moved by the change's
        // recorded coordinate changes, or lost when none are on record.
        if (!known?.has(tracked)) {
          tracked.target = restoreWorkbookRangeTarget(tracked.target, historyStructure.get(commit.origin.change), commit.origin.direction, commit.after.sheets);
          continue;
        }
        tracked.target = known.get(tracked)!;
      }
      tracked.target = rebaseWorkbookRangeTarget(tracked.target, changes, commit.after.sheets);
    }
    memory = reconcileWorkbookSelectionMemory(commit.after.sheets, memory);
    selection = reconcileWorkbookSessionSelection(commit.after.sheets, selection);
    selection = ownData({...selection, selection: memory[selection.activeSheetId] ?? selection.selection});
    if (commit.origin.kind === "command" && (executing?.command.kind === "sheet.create" || executing?.command.kind === "sheet.createFromRows" || executing?.command.kind === "sheet.duplicate" || executing?.command.kind === "pivot.showDetails")
      && executing.activateCreatedSheetAtEpoch === navigationEpoch && editing === executing.editAtSheetCreation) {
      const previousIds = new Set(commit.before.sheets.map(sheet => sheet.id));
      const created = commit.after.sheets.find(sheet => !previousIds.has(sheet.id));
      if (created) {
        selection = selectWorkbookSessionRange(commit.after.sheets, created.id, createSelection({row: 0, col: 0}));
        editing = null;
        if (executing.command.kind === "pivot.showDetails" || executing.command.kind === "sheet.createFromRows") selectedSheetObjectId = null;
      }
    }
    if (commit.origin.kind === "command" && executing?.command.kind === "pivot.showDetails"
      && executing.detailsClipboardEpoch === clipboardEpoch) {
      clipboardEpoch++; clipboard = null; retainedPasteSpecialSource = undefined;
    }
    if (commit.origin.kind === "command" && executing?.command.kind === "sheet.createFromRows"
      && executing.importedRowsClipboardEpoch === clipboardEpoch) {
      clipboardEpoch++; clipboard = null; retainedPasteSpecialSource = undefined;
    }
    if (commit.origin.kind === "command" && executing?.textToColumns?.clipboardEpoch === clipboardEpoch) {
      clipboardEpoch++; clipboard = null; retainedPasteSpecialSource = undefined;
    }
    if (commit.origin.kind === "command" && (executing?.command.kind === "chart.create" || executing?.command.kind === "slicer.create" || executing?.command.kind === "object.duplicate") && executing.selectCreatedObjectAtEpoch === navigationEpoch && !editing) {
      try {
        const sheetId = executing.command.kind === "object.duplicate" ? commit.before.object(executing.command.objectId)?.sheetId : executing.command.definition.sheetId;
        const created = sheetId ? commit.after.objects(sheetId).find(object => !commit.before.object(object.id)) : undefined;
        if (created?.sheetId === selection.activeSheetId) selectedSheetObjectId = created.id;
      } catch (error) {try {onListenerError(error);} catch { /* Reporting cannot prevent session publication. */ }}
    }
    if (commit.origin.kind === "command" && executing?.pivotInsertion?.epoch === navigationEpoch && !editing) {
      const previousIds = new Set(commit.before.pivotReports().map(report => report.id));
      const created = commit.after.pivotReports().find(report => !previousIds.has(report.id));
      if (created) {
        const anchor = created.anchor;
        selection = selectWorkbookSessionRange(commit.after.sheets, created.sheetId, createSelection(anchor));
        selectedSheetObjectId = null;
      }
    }
    const tableCommand = executing?.command.kind === "table.create" ? executing.command : null;
    if (commit.origin.kind === "command" && tableCommand
      && executing?.selectCreatedTableAtEpoch === navigationEpoch && !editing
      && commit.after.sheets.find(sheet => sheet.id === tableCommand.sheetId)?.visibility === "visible") {
      const command = tableCommand;
      selection = selectWorkbookSessionRange(commit.after.sheets, command.sheetId,
        {activeCell: command.start, ranges: [{start: command.start, end: command.end ?? command.start}]});
    }
    if (commit.origin.kind === "command") {
      if (executing?.nameBoxClipboardEpoch === clipboardEpoch || executing?.clipboardDismissalEpoch === clipboardEpoch) clipboardOverlayVisible = false;
      if (executing?.duplicateRemovalEpoch === navigationEpoch && !editing) {
        const result = commit.duplicateRemovals?.[0];
        if (result && commit.after.sheets.find(sheet => sheet.id === result.sheetId)?.visibility === "visible") {
          selection = selectWorkbookSessionRange(commit.after.sheets, result.sheetId, {activeCell: result.range.start, ranges: [result.range]});
          if (executing.duplicateRemovalClipboardEpoch === clipboardEpoch) {
            clipboardEpoch++; clipboard = null; retainedPasteSpecialSource = undefined;
          }
        }
      }
      if (executing?.structuralSelection?.command.kind === "session.shiftSelectionCells"
        && executing.structuralSelection.clipboardEpoch === clipboardEpoch) clipboardOverlayVisible = false;
      completeReplacementSelection(commit.after, executingReplacement); completeEdit(executing?.editCompletion);
      if (executing?.outline?.epoch === navigationEpoch && !editing && executing.outline.command.kind !== "session.groupSelection") {
        const intent = executing.outline;
        const next = reconcileWorkbookOutlineSelection(commit.after, intent.sheetId, intent.selection, intent.command.axis);
        if (next) {
          selection = selectWorkbookSessionRange(commit.after.sheets, next.activeSheetId, next.selection);
          navigationFocus = {selection: selection.selection, focus: next.focus};
        }
      }
      if (executing?.axisVisibility?.epoch === navigationEpoch && !editing) {
        const intent = executing.axisVisibility;
        const next = completeWorkbookAxisVisibility(commit.after, intent.sheetId, intent.selection, intent.command);
        if (next) {
          selection = selectWorkbookSessionRange(commit.after.sheets, next.activeSheetId, next.selection);
          navigationFocus = {selection: selection.selection, focus: next.focus};
        }
      }
      if (executing?.tableStructureEdit?.epoch === navigationEpoch && !editing) {
        const target = completeWorkbookTableStructureEdit(commit.after, executing.tableStructureEdit.command);
        if (target) selection = selectWorkbookSessionRange(commit.after.sheets, target.activeSheetId, target.selection);
      }
      if (executing?.selectionCompletion?.epoch === navigationEpoch && !editing) {
        const target = executing.selectionCompletion.target;
        let next = target.selection;
        if (executing.pasteClipboard?.source.readModel.axis || executing.pasteSpecial?.source.readModel.axis)
          next = completeWorkbookClipboardSelection(commit.after, target.activeSheetId, next);
        if (executing.structuralSelection) {
          const sheet = commit.after.sheet(target.activeSheetId);
          next = {activeCell: resolveMergeAnchor(sheet, next.activeCell), ranges: next.ranges.map(range => {
            const bounds = expandBoundsToMergedRegions(sheet, normalizeBounds(range));
            return {...range, start: bounds.topLeft, end: bounds.bottomRight};
          })};
        }
        selection = selectWorkbookSessionRange(commit.after.sheets, target.activeSheetId, next);
        if (executing.structuralSelection?.command.kind === "session.spliceSelection") {
          const axis = executing.structuralSelection.command.axis;
          const wholeAxis = getWholeAxisSelection(selection.selection.ranges)[`${axis}s`];
          if (wholeAxis) navigationFocus = {selection: selection.selection, focus: {...selection.selection.activeCell, axis}};
        }
      }
    }
    memory = ownData({...memory, [selection.activeSheetId]: selection.selection});
    if (commit.origin.kind === "command") selectionHistory.set(commit.history, {before, after: {selection, memory, targets: targetCheckpoint()}});
    publish();
  });
  const applySelection = (next: WorkbookSessionSelection, forcePublish = false, focus?: WorkbookSelectionFocus, objectId: string | null = null) => {
    // Even an unchanged selection supersedes navigation waiting on an edit.
    navigationEpoch++;
    const objectChanged = selectedSheetObjectId !== objectId; selectedSheetObjectId = objectId;
    const unchanged = sameWorkbookSessionSelection(selection, next);
    const previousFocus = snapshot.selectionFocus;
    // A no-op selection must retain its identity through later overlay-only
    // publications, otherwise active drags mistake that publication for navigation.
    selection = unchanged ? selection : next;
    navigationFocus = focus ? {selection: selection.selection, focus: ownData({...focus})} : null;
    const nextFocus = navigationFocus?.focus ?? next.selection.activeCell;
    const focusChanged = previousFocus.row !== nextFocus.row || previousFocus.col !== nextFocus.col || previousFocus.axis !== (nextFocus as WorkbookSelectionFocus).axis;
    memory = ownData({...memory, [next.activeSheetId]: selection.selection});
    if (!unchanged || objectChanged || focusChanged || forcePublish) publish();
  };
  /** Restore the selection captured when the pick began: a hidden or deleted sheet falls back to its nearest visible
   * neighbor (`reconcileWorkbookSessionSelection`), coordinates clamp to the sheet, and a still-present selected object is reselected. */
  const endReferencePick = (reselectObject = true) => {
    const prior = referencePick!.prior, sheets = runtime.snapshot().sheets;
    referencePick = null;
    const restored = reconcileWorkbookSessionSelection(sheets, prior);
    const objectId = reselectObject && prior.selectedSheetObjectId !== null && restored.activeSheetId === prior.activeSheetId && !editing
      && runtime.snapshot().object(prior.selectedSheetObjectId)?.sheetId === prior.activeSheetId ? prior.selectedSheetObjectId : null;
    applySelection(selectWorkbookSessionRange(sheets, restored.activeSheetId, restored.selection), true, undefined, objectId);
  };
  const select = (sheetId: string, input: Immutable<SelectionState>, focus?: WorkbookSelectionFocus) => {
    if (disposed) throw new Error("Workbook session is disposed.");
    applySelection(selectWorkbookSessionRange(runtime.snapshot().sheets, sheetId, input), false, focus);
  };
  const commitEdit = async (target?: WorkbookSessionSelection, after?: WorkbookCommand, focus?: WorkbookSelectionFocus): Promise<WorkbookCommandOutcome | null> => {
    if (disposed) throw new Error("Workbook session is disposed.");
    if (!editing || editing.view.status === "committing") return null;
    const pending = ownData({baseRevision: editing.baseRevision, view: {...editing.view, status: "committing" as const}});
    editing = pending;
    // Reserve this command's place before observers can submit follow-up work.
    const write = {kind: "cells.edit" as const, sheetId: pending.view.sheetId, expectedRevision: pending.baseRevision,
      ...pending.view.cell, input: pending.view.input};
    const operation = owner.execute({command: after ? {kind: "workbook.batch", commands: [write, ...(after.kind === "workbook.batch" ? after.commands : [after])]} : write,
      editCompletion: {draft: pending, epoch: navigationEpoch, ...(target ? {target} : {}), ...(focus ? {focus} : {})}});
    publish();
    try {
      const outcome = await operation;
      return outcome;
    } catch (error) {
      if (!disposed && editing === pending) {editing = ownData({...pending, view: {...pending.view, status: "editing"}}); publish();}
      throw error;
    }
  };
  const setEditInput = (input: string, start = input.length, end = start, autocompleteDismissed = false) => {
    if (disposed) throw new Error("Workbook session is disposed.");
    if (!editing) throw new Error("No active edit.");
    if (typeof input !== "string") throw new TypeError("Expected edit text.");
    const offsets = normalizeWorkbookEditSelection(input, start, end);
    if (editing.view.input === input && editing.view.selectionStart === offsets.selectionStart && editing.view.selectionEnd === offsets.selectionEnd) return;
    editing = ownData({baseRevision: editing.baseRevision, view: {sheetId: editing.view.sheetId, cell: editing.view.cell,
      input, ...offsets, autocompleteIndex: 0, signatureOptionIndex: -1, autocompleteDismissed, reference: null, status: "editing"}});
    publish();
  };
  const duplicateSheet = (sheetId: string, beforeSheetId: string | null) => {
    if (disposed) return Promise.reject(new Error("Workbook session is disposed."));
    return owner.execute({command: {kind: "sheet.duplicate", sheetId, beforeSheetId},
      activateCreatedSheetAtEpoch: ++navigationEpoch, editAtSheetCreation: editing, clipboardDismissalEpoch: clipboardEpoch});
  };
  const copySelection = (): WorkbookCopyResult => {
    if (disposed) throw new Error("Workbook session is disposed.");
    if (editing) return {status: "rejected", code: "editingUnavailable", message: "Grid copy is unavailable while editing a cell."};
    const captured = captureWorkbookClipboard(runtime.snapshot(), selection.activeSheetId, selection.selection);
    if (captured.status === "rejected") return captured;
    clipboardEpoch++; retainedPasteSpecialSource = undefined;
    clipboard = {source: captured.source, readModel: captured.readModel}; clipboardOverlayVisible = true;
    publish();
    return {status: "copied", clipboard: captured.readModel, text: captured.text};
  };
  const cutSelection = (): WorkbookCutResult => {
    if (disposed) throw new Error("Workbook session is disposed.");
    if (editing) return {status: "rejected", code: "editingUnavailable", message: "Grid cut is unavailable while editing a cell."};
    const captured = captureWorkbookClipboard(runtime.snapshot(), selection.activeSheetId, selection.selection, "cut");
    if (captured.status === "rejected") return captured;
    clipboardEpoch++; retainedPasteSpecialSource = undefined;
    clipboard = {source: captured.source, readModel: captured.readModel}; clipboardOverlayVisible = true;
    publish();
    return {status: "cut", clipboard: captured.readModel, text: captured.text};
  };
  const pasteClipboard = (insertShift?: "down" | "right", insertMode?: "cut" | "copy"): Promise<WorkbookCommandOutcome> => {
    if (disposed) return Promise.reject(new Error("Workbook session is disposed."));
    if (editing) return Promise.resolve({status: "rejected", code: "editingUnavailable", message: "Grid paste is unavailable while editing a cell."});
    if (!clipboard) return Promise.resolve({status: "rejected", code: "clipboardEmpty", message: "There is no copied range to paste."});
    if (insertMode && clipboard.source.readModel.mode !== insertMode)
      return Promise.resolve({status: "rejected", code: insertMode === "cut" ? "invalidInsertCut" : "invalidInsertCopied", message: `Cell insertion requires a ${insertMode} range.`});
    return owner.execute({command: {kind: "workbook.batch", commands: []}, pasteClipboard: {
      source: clipboard.source, selection: selection.selection, sheetId: selection.activeSheetId, start: {...selection.selection.activeCell}, epoch: navigationEpoch, ...(insertShift === undefined ? {} : {insertShift})}});
  };
  const moveHistory = async (direction: "undo" | "redo"): Promise<WorkbookCommandOutcome | null> => {
    pivotCommandQueue.cancel(); slicerCommandQueue.cancel();
    const submittedClipboardEpoch = clipboardEpoch;
    const outcome = await owner[direction]();
    if (outcome?.status === "committed" && !disposed && clipboardEpoch === submittedClipboardEpoch) dismissClipboardOverlay();
    return outcome;
  };
  const captureFormatPainter = () => {
    if (disposed) throw new Error("Workbook session is disposed.");
    if (editing) return {status: "rejected" as const, code: "editingUnavailable", message: "Format painter is unavailable while editing a cell."};
    const captured = captureWorkbookFormatting(runtime.snapshot(), selection.activeSheetId, selection.selection);
    if (captured.status === "rejected") return captured;
    formatPainter = captured.source; formatPainterEpoch++;
    clipboardOverlayVisible = false;
    publish(); return {status: "captured" as const};
  };
  const cancelFormatPainter = () => {
    if (disposed) throw new Error("Workbook session is disposed.");
    if (!formatPainter) return false;
    formatPainter = null; formatPainterEpoch++; publish(); return true;
  };
  const paintFormats = (): Promise<WorkbookCommandOutcome> => {
    if (disposed) return Promise.reject(new Error("Workbook session is disposed."));
    if (editing) return Promise.resolve({status: "rejected", code: "editingUnavailable", message: "Format painter is unavailable while editing a cell."});
    if (!formatPainter) return Promise.resolve({status: "rejected", code: "formatPainterEmpty", message: "Capture formatting before painting."});
    return owner.execute({command: {kind: "workbook.batch", commands: []}, formatPainterEpoch, pasteSpecial: {
      source: formatPainter, sheetId: selection.activeSheetId, selection: selection.selection,
      options: {mode: "formats", operation: "none", skipBlanks: false, transpose: false}, epoch: navigationEpoch}});
  };
  const pasteSpecial = (options: WorkbookPasteSpecialOptions): Promise<WorkbookCommandOutcome> => {
    if (disposed) return Promise.reject(new Error("Workbook session is disposed."));
    if (editing) return Promise.resolve({status: "rejected", code: "editingUnavailable", message: "Paste Special is unavailable while editing a cell."});
    const source = retainedPasteSpecialSource === undefined ? clipboard?.source : retainedPasteSpecialSource;
    if (!source) return Promise.resolve({status: "rejected", code: "clipboardEmpty", message: "There is no copied range to paste."});
    return owner.execute({clipboardDismissalEpoch: clipboardEpoch, command: {kind: "workbook.batch", commands: []}, pasteSpecial: {
      source, sheetId: selection.activeSheetId, selection: selection.selection, options, epoch: navigationEpoch}});
  };
  const pasteSpecialDocuments = (input: unknown, options: WorkbookPasteSpecialOptions): Promise<WorkbookCommandOutcome> => {
    if (disposed) return Promise.reject(new Error("Workbook session is disposed."));
    if (editing) return Promise.resolve({status: "rejected", code: "editingUnavailable", message: "Paste Special is unavailable while editing a cell."});
    const prepared = prepareWorkbookClipboardDocuments(input);
    if (prepared.status === "rejected") return Promise.resolve(prepared);
    return owner.execute({clipboardDismissalEpoch: clipboardEpoch, command: {kind: "workbook.batch", commands: []}, pasteSpecial: {
      source: prepared.source, sheetId: selection.activeSheetId, selection: selection.selection, options, epoch: navigationEpoch}});
  };
  const exportClipboardDocuments = () => {
    if (disposed) throw new Error("Workbook session is disposed.");
    return clipboard ? Object.freeze(clipboard.source.captures.map(source => exportWorkbookRangeDocument(source))) : null;
  };
  const pasteClipboardDocuments = (input: unknown): Promise<WorkbookCommandOutcome> => {
    if (disposed) return Promise.reject(new Error("Workbook session is disposed."));
    if (editing) return Promise.resolve({status: "rejected", code: "editingUnavailable", message: "Grid paste is unavailable while editing a cell."});
    const prepared = prepareWorkbookClipboardDocuments(input);
    if (prepared.status === "rejected") return Promise.resolve(prepared);
    return owner.execute({command: {kind: "workbook.batch", commands: []}, pasteClipboard: {
      source: prepared.source, sheetId: selection.activeSheetId, start: {...selection.selection.activeCell}, selection: selection.selection, epoch: navigationEpoch, retainForSpecialAtClipboardEpoch: clipboardEpoch}});
  };
  const dismissClipboardOverlay = () => {
    if (disposed) throw new Error("Workbook session is disposed.");
    if (clipboardOverlayVisible) {clipboardOverlayVisible = false; publish();}
  };
  const clearClipboard = () => {
    if (disposed) throw new Error("Workbook session is disposed.");
    clipboardEpoch++;
    if (clipboard || retainedPasteSpecialSource !== undefined) {clipboard = null; retainedPasteSpecialSource = undefined; publish();}
  };
  const pasteText = (text: string): Promise<WorkbookCommandOutcome> => {
    if (disposed) return Promise.reject(new Error("Workbook session is disposed."));
    if (editing) return Promise.resolve({status: "rejected", code: "editingUnavailable", message: "Grid paste is unavailable while editing a cell."});
    return owner.execute({command: {kind: "workbook.batch", commands: []}, pasteText: {
      text, sheetId: selection.activeSheetId, start: {...selection.selection.activeCell}, epoch: navigationEpoch, clipboardEpoch}});
  };
  const fillSelection = (options: WorkbookFillOptions): Promise<WorkbookCommandOutcome> => {
    if (disposed) return Promise.reject(new Error("Workbook session is disposed."));
    if (editing) return Promise.resolve({status: "rejected", code: "editingUnavailable", message: "Grid fill is unavailable while editing a cell."});
    if (selection.selection.ranges.length !== 1)
      return Promise.resolve({status: "rejected", code: "invalidFillSelection", message: "Fill requires one selected range."});
    return owner.execute({command: {kind: "range.fill", sheetId: selection.activeSheetId, range: toRuntimeCellRange(selection.selection.ranges[0]), options}});
  };
  const formatSelection = (format: CellFormattingPatch) => owner.execute({command: {
    kind: "cells.formatRanges", sheetId: selection.activeSheetId, ranges: toWholeAxisCommandRanges(selection.selection.ranges), format,
  }, clipboardDismissalEpoch: clipboardEpoch});
  const clearSelection = (mode: "content" | "formatting" | "all"): Promise<WorkbookCommandOutcome> => {
    if (disposed) return Promise.reject(new Error("Workbook session is disposed."));
    if (!["content", "formatting", "all"].includes(mode))
      return Promise.resolve({status: "rejected", code: "invalidRangeClear", message: "Unknown selection clear mode."});
    if (editing) return Promise.resolve({status: "unchanged", snapshot: runtime.snapshot()});
    const overlayEpoch = clipboardEpoch;
    const pending = owner.execute({command: {kind: mode === "content" ? "cells.clearContent" : mode === "formatting" ? "cells.clearFormatting" : "cells.clearAll",
      sheetId: selection.activeSheetId, ranges: mode === "content" ? selection.selection.ranges.map(toRuntimeCellRange)
        : toWholeAxisCommandRanges(selection.selection.ranges)}});
    return pending.then(outcome => {
      if (outcome.status !== "rejected" && !disposed && clipboardEpoch === overlayEpoch && clipboardOverlayVisible) {
        clipboardOverlayVisible = false; publish();
      }
      return outcome;
    });
  };
  const relativeFormatSelection = (intent: RelativeFormat) => owner.execute({command: {
    kind: "cells.formatRanges", sheetId: selection.activeSheetId, ranges: toWholeAxisCommandRanges(selection.selection.ranges), format: {},
  }, relativeFormat: {...intent, cell: selection.selection.activeCell}, clipboardDismissalEpoch: clipboardEpoch});
  const applyBorderPreset = (preset: BorderPreset) => owner.execute({command: {
    kind: "cells.borderPreset", sheetId: selection.activeSheetId, ranges: selection.selection.ranges.map(toRuntimeCellRange), preset, style: borderStyle,
  }, clipboardDismissalEpoch: clipboardEpoch});
  const selectMatchingCells = (query: (workbook: WorkbookSnapshot, sheetId: string, ranges: readonly Immutable<CellRange>[]) => readonly Immutable<CellRange>[]) => {
    if (disposed) throw new Error("Workbook session is disposed.");
    try {
      const workbook = runtime.snapshot(), sheetId = selection.activeSheetId;
      let search = selection.selection.ranges;
      if (search.length === 1 && search[0].start.row === search[0].end.row && search[0].start.col === search[0].end.col)
        search = [workbook.usedRange(sheetId) ?? search[0]];
      const found = query(workbook, sheetId, search);
      if (!found.length) return ownData({ok: false as const, code: "noMatchingCells" as const});
      const sheet = workbook.sheet(sheetId);
      const ranges = found.map(range => {
        const bounds = expandBoundsToMergedRegions(sheet, normalizeBounds(range));
        return {...range, start: bounds.topLeft, end: bounds.bottomRight};
      });
      const next = selectWorkbookSessionRange(workbook.sheets, sheetId,
        {activeCell: resolveMergeAnchor(sheet, found[0].start), ranges});
      const wasEditing = editing !== null; editing = null;
      applySelection(next, wasEditing);
      return ownData({ok: true as const});
    } catch (error) {
      if (error instanceof CalculationLimitError) return ownData({ok: false as const, code: "calculationLimit" as const});
      throw error;
    }
  };

  const replaceOne = async (options: WorkbookSessionReplaceOptions, target?: ReplacementTarget, advance = false): Promise<WorkbookReplaceAndFindResult> => {
    if (disposed) throw new Error("Workbook session is disposed.");
    const outcome = await owner.execute({command: {kind: "workbook.batch", commands: []}, replaceOne: {
      options: {...options, sheetId: selection.activeSheetId}, target,
      start: {sheetId: selection.activeSheetId, ...selection.selection.activeCell}, epoch: navigationEpoch, edit: editing, advance,
    }});
    if (outcome.status === "rejected") return ownData({ok: false, code: outcome.code});
    if (!outcome.replacementMatch) throw new Error("Replacement completed without a matched cell.");
    return ownData({ok: true, match: outcome.replacementMatch, replacementCount: outcome.replacementCount ?? 0, nextMatch: outcome.nextReplacementMatch});
  };
  const pivotCommandQueue = new WorkbookPivotCommandQueue(() => runtime.snapshot());
  const executePivotEditor = (command: WorkbookPivotEditorCommand) => {
    const epoch = navigationEpoch;
    const dispatch = (prepared: WorkbookPivotEditorCommand) => owner[prepared.kind === "session.editPivotField" ? "executeConcurrent" : isBackgroundWorkbookPivotEditorCommand(prepared) ? "executeBackground" : "execute"]({expectedRevision: prepared.expectedRevision, command: {kind: "workbook.batch", commands: []}, pivotEditor: prepared, pivotEditorEpoch: epoch});
    if (command.kind === "session.refreshPivot" || command.kind === "session.refreshAllPivots") {
      const reports = runtime.snapshot().pivotReports();
      const sources = reports.filter(report => command.kind === "session.refreshAllPivots" || report.id === command.pivotId).map(report => report.sourceId);
      return slicerCommandQueue.execute(command, sources, dispatch);
    }
    return command.kind === "session.editPivotField" || command.kind === "session.patchPivotMeasure" || command.kind === "session.patchPivotPresentation"
      ? pivotCommandQueue.execute(command, dispatch) : dispatch(command);
  };
  const executeSlicerSelection = (command: WorkbookSlicerSelectionCommand | WorkbookTimelineRangeCommand) => {
    const object = runtime.snapshot().object(command.objectId);
    const sources = object?.kind === "slicer" ? [object.slicer.sourceId] : [];
    return slicerCommandFeedback.execute(command.objectId, () => slicerCommandQueue.execute(command, sources, captured =>
      captured.kind === "session.selectSlicerMembers"
        ? owner.executeBackground({expectedRevision: captured.expectedRevision, command: {kind: "workbook.batch", commands: []}, slicerSelection: captured})
        : owner.execute({expectedRevision: captured.expectedRevision, command: {kind: "workbook.batch", commands: []}, timelineRange: captured})));
  };
  const session: WorkbookSession = Object.freeze({
    requestCellShiftAvailability: () => {
      if (disposed) return Promise.resolve();
      const captured = snapshot, epoch = navigationEpoch, edit = editing;
      const current = () => !disposed && navigationEpoch === epoch && editing === edit && runtime.snapshot() === captured.workbook;
      if (cellShiftCheck && current() && cellShiftCheck.workbook === captured.workbook && cellShiftCheck.epoch === epoch
        && cellShiftCheck.edit === edit && !getWorkbookCellShiftReadModel(captured).retryable) return cellShiftCheck.request;
      let finish!: () => void;
      const request = new Promise<void>(resolve => {finish = resolve;});
      const check = {workbook: captured.workbook, epoch, edit, request,
        model: ownData<WorkbookCellShiftAvailabilityReadModel>({status: "checking", results: []})};
      cellShiftCheck = check;
      publish();
      void Promise.resolve().then(async () => {
        try {
          if (!current() || cellShiftCheck !== check) return;
          const results = await Promise.all(getWorkbookCellShiftReadModel(captured).options.filter(option => option.checkable).map(async option => {
            const prepared = prepareWorkbookCellShiftSelection(captured.workbook, captured.activeSheetId, captured.selection, option.command);
            const availability = prepared.status === "prepared" ? await runtime.checkCellShift(prepared.command)
              : {status: "unavailable" as const, revision: captured.workbook.revision, code: prepared.code, message: prepared.message};
            return {axis: option.axis, operation: option.operation, availability};
          }));
          if (!current() || cellShiftCheck !== check) return;
          check.model = ownData({status: "ready", results}); publish();
        } catch (error) {
          if (current() && cellShiftCheck === check) {
            const message = error instanceof Error ? error.message : "Cell shift planning failed.";
            check.model = ownData({status: "ready", results: (["insert", "delete"] as const).flatMap(operation =>
              (["row", "column"] as const).map(axis => ({axis, operation,
                availability: {status: "unavailable" as const, revision: captured.workbook.revision, code: "cellShiftPlanningFailed", message}})))});
            publish();
          }
        } finally {finish();}
      }).catch(error => {try {onListenerError(error);} catch { /* Reporting cannot change session state. */ }});
      return request;
    },
    setPrintScope: (scope: SpreadsheetPrintScope) => {
      if (disposed) return false;
      if (scope !== "selection" && scope !== "active-sheet" && scope !== "workbook") throw new TypeError("Unknown print scope.");
      if (scope === printScope) return false;
      printScope = scope; publish(); return true;
    },
    setChartReference: (source: WorkbookChartReferenceHighlightSource | null) => {
      if (disposed) throw new Error("Workbook session is disposed.");
      const next = source === null ? null : captureWorkbookChartReferenceHighlightSource(source);
      if (JSON.stringify(next) === JSON.stringify(chartReference)) return;
      chartReference = next; publish();
    },
    snapshot: () => snapshot,
    captureNavigation: () => ownData({activeSheetId: selection.activeSheetId, selections: memory}),
    clearValidationFeedback: (id?: number) => {
      if (disposed) throw new Error("Workbook session is disposed.");
      if (!validationFeedback || id !== undefined && id !== validationFeedback.id) return;
      validationFeedback = null; publish();
    },
    selectSheetObject: (objectId: string | null) => {
      if (disposed) throw new Error("Workbook session is disposed.");
      if (objectId !== null && typeof objectId !== "string") throw new TypeError("Expected a sheet object identity.");
      if (editing || objectId !== null && runtime.snapshot().object(objectId)?.sheetId !== selection.activeSheetId) return false;
      if (selectedSheetObjectId === objectId) return false;
      navigationEpoch++; selectedSheetObjectId = objectId; publish(); return true;
    },
    beginReferencePick: (request: WorkbookReferencePickRequest) => {
      if (disposed) throw new Error("Workbook session is disposed.");
      const captured = captureWorkbookReferencePickRequest(runtime.snapshot(), request);
      if (editing) return false;
      const prior = referencePick?.prior ?? {activeSheetId: selection.activeSheetId, selection: selection.selection, selectedSheetObjectId};
      referencePick = ownData({...captured, prior, moved: !sameWorkbookSessionSelection(prior, selection)});
      publish(); return true;
    },
    trackRangeTarget: (sheetId: string, captured: Immutable<SelectionState>): WorkbookRangeTargetTracker => {
      if (disposed) throw new Error("Workbook session is disposed.");
      const tracked: TrackedTarget = {target: rebaseWorkbookRangeTarget({status: "resolved", sheetId, selection: ownData(captured)}, [], runtime.snapshot().sheets)};
      trackedTargets.add(tracked);
      return {read: () => tracked.target, dispose: () => {trackedTargets.delete(tracked); tracked.target = null;}};
    },
    commitReferencePick: (): WorkbookReferencePickCommitResult => {
      if (disposed) throw new Error("Workbook session is disposed.");
      const model = getWorkbookReferencePickReadModel(snapshot);
      if (!model) return Object.freeze({status: "rejected", code: "notPicking"});
      if (model.error) return Object.freeze({status: "rejected", code: model.error});
      endReferencePick();
      return ownData(model.projection ? {status: "committed", targetId: model.targetId, ...model.projection} : {status: "unchanged", targetId: model.targetId});
    },
    cancelReferencePick: (options?: {readonly reselectObject?: boolean}) => {
      if (disposed) throw new Error("Workbook session is disposed.");
      if (!referencePick) return false;
      endReferencePick(options?.reselectObject !== false); return true;
    },
    markReferencePickGesture: () => {
      if (disposed) throw new Error("Workbook session is disposed.");
      if (!referencePick) return false;
      if (!referencePick.moved) {referencePick = ownData({...referencePick, moved: true}); publish();}
      return true;
    },
    setConditionalFormatReference: (source: WorkbookConditionalFormatReference | null) => {
      if (disposed) throw new Error("Workbook session is disposed.");
      const next = source === null ? null : captureWorkbookConditionalFormatReference(runtime.snapshot(), source);
      if (JSON.stringify(next) === JSON.stringify(conditionalFormatReference)) return;
      conditionalFormatReference = next; publish();
    },
    startFormulaSuggestion: (functionKind: WorkbookFormulaSuggestionFunction) => {
      if (disposed) throw new Error("Workbook session is disposed.");
      if (!WORKBOOK_FORMULA_SUGGESTION_FUNCTIONS.includes(functionKind)) throw new TypeError("Unknown formula suggestion.");
      const suggestion = getWorkbookFormulaSuggestionsReadModel(snapshot).options.find(option => option.function === functionKind)!;
      if (!suggestion.enabled) return false;
      const submittedClipboardEpoch = clipboardEpoch;
      session.beginEdit(suggestion.formula);
      if (clipboardEpoch === submittedClipboardEpoch) clearClipboard();
      return true;
    },
    beginEdit: (initialInput?: string) => {
      if (disposed) throw new Error("Workbook session is disposed.");
      if (initialInput !== undefined && typeof initialInput !== "string") throw new TypeError("Expected edit text.");
      navigationEpoch++;
      const workbook = runtime.snapshot(), sheetId = selection.activeSheetId;
      const cell = resolveMergeAnchor(workbook.sheet(sheetId), selection.selection.activeCell);
      const input = initialInput ?? workbook.cellEditorInput(sheetId, cell);
      if (formatPainter) {formatPainter = null; formatPainterEpoch++;}
      clipboardOverlayVisible = false;
      editing = ownData({baseRevision: workbook.revision, view: {sheetId, cell,
        input, selectionStart: input.length, selectionEnd: input.length, autocompleteIndex: 0, signatureOptionIndex: -1, autocompleteDismissed: initialInput === undefined, reference: null, status: "editing"}});
      publish();
    },
    setEditInput,
    canPickFormulaReference: () => !disposed && canPickWorkbookFormulaReference(snapshot),
    moveFormulaReference: (direction: WorkbookNavigationDirection, extend = false) => {
      if (disposed) throw new Error("Workbook session is disposed.");
      if (!["up", "down", "left", "right"].includes(direction) || !editing || !canPickWorkbookFormulaReference(snapshot)) return false;
      const reference = editing.view.reference;
      const sheetId = reference?.sheetId ?? selection.activeSheetId;
      const sheet = snapshot.workbook.sheets.find(sheet => sheet.id === sheetId && sheet.visibility === "visible");
      if (!sheet) return false;
      const origin = reference?.current ?? editing.view.cell;
      const clamped = {row: Math.min(origin.row, sheet.rows - 1), col: Math.min(origin.col, sheet.columns - 1)};
      const next = navigateWorkbookSelection(snapshot.workbook.sheet(sheetId), createSelection(clamped), direction, false);
      return session.pickFormulaReference(sheetId, next.selection.activeCell, extend, reference?.axis);
    },
    pickFormulaReference: (sheetId: string, cell: {readonly row: number; readonly col: number}, extend = false, axis?: "row" | "column" | "all") => {
      if (disposed) throw new Error("Workbook session is disposed.");
      const result = prepareWorkbookReferencePick(snapshot, sheetId, cell, extend, axis);
      if (!result || !editing) return false;
      editing = ownData({...editing, view: {...editing.view, input: result.value, selectionStart: result.cursor,
        selectionEnd: result.cursor, reference: result.referenceState, autocompleteDismissed: true,
        autocompleteIndex: 0, signatureOptionIndex: -1, rejectionCode: undefined}});
      publish(); return true;
    },
    finishFormulaReference: () => {
      if (disposed) throw new Error("Workbook session is disposed.");
      if (!editing?.view.reference || editing.view.status === "committing") return;
      editing = ownData({...editing, view: {...editing.view, reference: null}}); publish();
    },
    setFormulaAssistIndex: (menu: "autocomplete" | "signature", index: number) => {
      if (disposed) throw new Error("Workbook session is disposed.");
      const assist = getWorkbookFormulaAssistReadModel(snapshot);
      if (!editing || assist.status !== "available" || !Number.isSafeInteger(index) || index < 0) return false;
      const help = assist.result.signature;
      const count = menu === "autocomplete" ? assist.result.autocomplete?.suggestions.length ?? 0
        : menu === "signature" && help && help.activeParameterIndex !== null
          ? help.signature.parameters[help.activeParameterIndex]?.options?.length ?? 0 : 0;
      if (index >= count) return false;
      const field = menu === "autocomplete" ? "autocompleteIndex" : "signatureOptionIndex";
      if (editing.view[field] === index) return true;
      editing = ownData({...editing, view: {...editing.view, [field]: index}});
      publish(); return true;
    },
    applyFormulaSignatureOption: (value: string) => {
      if (disposed) throw new Error("Workbook session is disposed.");
      const assist = getWorkbookFormulaAssistReadModel(snapshot);
      if (!editing || assist.status !== "available") return false;
      const help = assist.result.signature;
      if (!help || help.activeParameterIndex === null || !help.signature.parameters[help.activeParameterIndex]?.options?.some(option => option.value === value)) return false;
      const input = editing.view.input;
      setEditInput(input.slice(0, help.argumentStart) + value + input.slice(help.argumentEnd), help.argumentStart + value.length);
      return true;
    },
    handleFormulaAssistKey: (key: string) => {
      if (disposed) throw new Error("Workbook session is disposed.");
      if (!["ArrowDown", "ArrowUp", "Enter", "Tab", "Escape"].includes(key)) return false;
      const assist = getWorkbookFormulaAssistReadModel(snapshot);
      if (!editing || assist.status !== "available") return false;
      const autocomplete = assist.result.autocomplete;
      const help = assist.result.signature;
      const options = help && help.activeParameterIndex !== null ? help.signature.parameters[help.activeParameterIndex]?.options ?? [] : [];
      const completing = Boolean(autocomplete?.suggestions.length);
      const count = completing ? autocomplete!.suggestions.length : options.length;
      const index = completing ? assist.autocompleteIndex : assist.signatureOptionIndex;
      if (!count) return false;
      if (key === "Enter" || key === "Tab") return completing
        ? session.applyFormulaCompletion(autocomplete!.suggestions[index].key)
        : session.applyFormulaSignatureOption(options[index].value);
      if (key === "Escape" && !completing) return false;
      const nextIndex = (index + (key === "ArrowUp" ? count - 1 : 1)) % count;
      editing = ownData({...editing, view: {...editing.view, ...(key === "Escape" ? {autocompleteDismissed: true}
        : completing ? {autocompleteIndex: nextIndex} : {signatureOptionIndex: nextIndex})}});
      publish(); return true;
    },
    applyFormulaCompletion: (key: string) => {
      if (disposed) throw new Error("Workbook session is disposed.");
      const assist = getWorkbookFormulaAssistReadModel(snapshot);
      if (!editing || assist.status !== "available" || !assist.result.autocomplete) return false;
      const result = assist.result.autocomplete;
      const suggestion = result.suggestions.find(suggestion => suggestion.key === key);
      if (!suggestion) return false;
      const applied = applyFormulaAutocompleteSuggestion(editing.view.input, suggestion, {...result, suggestions: [...result.suggestions]});
      setEditInput(applied.value, applied.cursor, applied.cursor, !suggestion.continueAutocomplete);
      return true;
    },
    setEditSelection: (start: number, end: number) => {
      if (disposed) throw new Error("Workbook session is disposed.");
      if (!editing) throw new Error("No active edit.");
      const offsets = normalizeWorkbookEditSelection(editing.view.input, start, end);
      if (editing.view.status === "committing" || offsets.selectionStart === editing.view.selectionStart && offsets.selectionEnd === editing.view.selectionEnd) return;
      editing = ownData({...editing, view: {...editing.view, ...offsets, autocompleteIndex: 0, signatureOptionIndex: -1, reference: null}});
      publish();
    },
    insertEditText: (text: string) => {
      if (disposed) throw new Error("Workbook session is disposed.");
      if (!editing) throw new Error("No active edit.");
      if (typeof text !== "string") throw new TypeError("Expected inserted text.");
      const {input, selectionStart, selectionEnd} = editing.view;
      setEditInput(input.slice(0, selectionStart) + text + input.slice(selectionEnd), selectionStart + text.length);
    },
    cancelEdit: () => {
      if (disposed) throw new Error("Workbook session is disposed.");
      if (!editing) return;
      navigationEpoch++;
      editing = null; publish();
    },
    commitEdit: () => commitEdit(),
    commitEditAndTab: async (backwards = false) => {
      if (disposed) throw new Error("Workbook session is disposed.");
      if (!editing || editing.view.status === "committing") return null;
      const {sheetId, cell} = editing.view;
      const sheet = snapshot.workbook.sheets.find(sheet => sheet.id === sheetId);
      if (!sheet || sheet.visibility !== "visible" || cell.row >= sheet.rows || cell.col >= sheet.columns) return commitEdit();
      const next = prepareWorkbookTabNavigation({...snapshot, activeSheetId: sheetId, selection: createSelection(cell)}, backwards);
      return commitEdit({activeSheetId: sheetId, selection: next.selection}, "command" in next ? next.command : undefined);
    },
    commitEditAndNavigate: async (direction: WorkbookNavigationDirection) => {
      if (disposed) throw new Error("Workbook session is disposed.");
      if (!["up", "down", "left", "right"].includes(direction)) throw new RangeError("Invalid navigation direction.");
      if (!editing || editing.view.status === "committing") return null;
      const {sheetId, cell} = editing.view;
      const workbook = runtime.snapshot();
      const sheet = workbook.sheets.find(sheet => sheet.id === sheetId);
      // A removed/hidden/shrunk source must follow normal edit rejection rather
      // than failing while constructing an unrelated navigation destination.
      if (!sheet || sheet.visibility !== "visible" || cell.row >= sheet.rows || cell.col >= sheet.columns) return commitEdit();
      const next = navigateWorkbookSelection(workbook.sheet(sheetId), createSelection(cell), direction, false);
      return commitEdit(selectWorkbookSessionRange(workbook.sheets, sheetId, next.selection));
    },
    prepareContextMenu: async (sheetId: string, target: WorkbookContextMenuTarget): ReturnType<WorkbookSession["prepareContextMenu"]> => {
      if (disposed) throw new Error("Workbook session is disposed.");
      const next = resolveWorkbookContextMenuSelection(snapshot, sheetId, target);
      const epoch = navigationEpoch;
      if (editing) {
        if (editing.view.status === "committing") return {status: "rejected", code: "editingUnavailable", message: "A cell edit is still committing."};
        const outcome = await commitEdit(selectWorkbookSessionRange(snapshot.workbook.sheets, sheetId, next.selection), undefined, next.focus);
        if (outcome?.status === "rejected") return outcome;
        if (disposed || navigationEpoch !== epoch || editing) return {status: "rejected", code: "selectionChanged", message: "The context menu target changed."};
      } else select(sheetId, next.selection, next.focus);
      if (next.kind === "cell" && getWorkbookCellShiftReadModel(snapshot).canCheck) {
        const preparedEpoch = navigationEpoch, workbook = snapshot.workbook;
        await session.requestCellShiftAvailability();
        if (disposed || navigationEpoch !== preparedEpoch || editing || snapshot.workbook !== workbook)
          return {status: "rejected", code: "selectionChanged", message: "The context menu target changed."};
      }
      return {status: "ready", snapshot, readModel: getWorkbookContextMenuReadModel(snapshot, next.kind)};
    },
    selectHeader: async (sheetId: string, header: WorkbookHeaderSelection, extend = false, add = false) => {
      if (disposed) throw new Error("Workbook session is disposed.");
      const sheet = snapshot.workbook.sheet(sheetId);
      if (sheet.visibility !== "visible") throw new RangeError("Selection requires a visible worksheet.");
      if (!["row", "column", "all"].includes(header.kind)) throw new RangeError("Unknown header selection.");
      if (header.kind !== "all" && (!Number.isSafeInteger(header.index) || header.index < 0
        || header.index >= (header.kind === "row" ? sheet.rows : sheet.columns))) throw new RangeError("Header is outside its worksheet.");
      if (session.canPickFormulaReference()
        && session.pickFormulaReference(sheetId, {row: header.kind === "row" ? header.index : 0,
          col: header.kind === "column" ? header.index : 0}, extend, header.kind)) return null;
      const previous = extend && !add && snapshot.activeSheetId === sheetId ? snapshot.selection.activeCell : null;
      const active = header.kind === "all" ? {row: 0, col: 0} : header.kind === "row"
        ? {row: previous?.row ?? header.index, col: previous?.col ?? 0}
        : {row: previous?.row ?? 0, col: previous?.col ?? header.index};
      const range = header.kind === "all" ? {start: {row: 0, col: 0}, end: {row: sheet.rows - 1, col: sheet.columns - 1}}
        : header.kind === "row" ? {start: {row: active.row, col: 0}, end: {row: header.index, col: sheet.columns - 1}}
          : {start: {row: 0, col: active.col}, end: {row: sheet.rows - 1, col: header.index}};
      const retained = header.kind !== "all" && snapshot.activeSheetId === sheetId
        ? add ? snapshot.selection.ranges : extend ? snapshot.selection.ranges.slice(0, -1) : [] : [];
      const target = {activeCell: resolveWorkbookHeaderActiveCell(sheet, active, header.kind), ranges: [...retained,
        resolveWholeArea(sheet, range, header.kind === "row" ? "rows" : header.kind === "column" ? "columns" : "sheet")]};
      const focus = header.kind === "all" ? {...target.activeCell, axis: "none" as const} : header.kind === "row"
        ? {row: header.index, col: target.activeCell.col, axis: "row" as const} : {row: target.activeCell.row, col: header.index, axis: "column" as const};
      if (editing?.view.status === "editing") return commitEdit(selectWorkbookSessionRange(snapshot.workbook.sheets, sheetId, target), undefined, focus);
      select(sheetId, target, focus); return null;
    },
    selectCell: async (sheetId: string, cell: {readonly row: number; readonly col: number}, extend = false, add = false) => {
      if (disposed) throw new Error("Workbook session is disposed.");
      const sheet = snapshot.workbook.sheet(sheetId);
      if (sheet.visibility !== "visible") throw new RangeError("Selection requires a visible worksheet.");
      const selected = selectWorkbookCell(sheet, cell, extend && !add && snapshot.activeSheetId === sheetId ? snapshot.selection : null);
      const target = add && snapshot.activeSheetId === sheetId ? {...selected, ranges: [...snapshot.selection.ranges, ...selected.ranges]} : selected;
      if (session.canPickFormulaReference() && session.pickFormulaReference(sheetId, cell, extend)) return null;
      if (editing?.view.status === "editing") return session.commitEditAndSelect(sheetId, target);
      select(sheetId, target, cell); return null;
    },
    commitEditAndSelect: async (sheetId: string, input: Immutable<SelectionState>) => {
      if (disposed) throw new Error("Workbook session is disposed.");
      const target = selectWorkbookSessionRange(runtime.snapshot().sheets, sheetId, input);
      if (!editing) {select(sheetId, target.selection); return null;}
      return commitEdit(target);
    },
    moveSheetBefore: (sheetId: string, beforeSheetId: string | null) => owner.execute({command: {kind: "sheet.moveBefore", sheetId, beforeSheetId}, clipboardDismissalEpoch: clipboardEpoch}),
    duplicateSheet,
    fillSelection,
    formatSelection,
    clearSelection,
    applyBorderPreset,
    setBorderStyle: (input: Partial<BorderStyle>) => {
      if (disposed) throw new Error("Workbook session is disposed.");
      const style = ownData(input);
      let color: BorderStyle["color"] | undefined;
      try {color = style.color === undefined ? undefined : normalizeColorSpec(style.color);}
      catch {throw new TypeError("Invalid border style.");}
      if (!style || typeof style !== "object" || Array.isArray(style) || Object.keys(style).some(key => !["color", "width", "lineStyle"].includes(key))
        || style.width !== undefined && !Number.isFinite(style.width)
        || style.lineStyle !== undefined && !["solid", "dotted", "dashed", "double"].includes(style.lineStyle)) throw new TypeError("Invalid border style.");
      const next = ownData(createBorderStyle({...borderStyle, ...style,
        ...(color === undefined ? {} : {color})}));
      if (colorSpecsEqual(next.color, borderStyle.color) && next.width === borderStyle.width && next.lineStyle === borderStyle.lineStyle) return;
      borderStyle = next; publish();
    },
    createSheet: (name: string, index?: number) => {
      if (disposed) return Promise.reject(new Error("Workbook session is disposed."));
      return owner.execute({command: {kind: "sheet.create", name, ...(index === undefined ? {} : {index})},
        activateCreatedSheetAtEpoch: ++navigationEpoch, editAtSheetCreation: editing, clipboardDismissalEpoch: clipboardEpoch});
    },
    importRows: (name: string, rows: readonly (readonly string[])[], options?: WorkbookRowImportOptions) => {
      if (disposed) return Promise.reject(new Error("Workbook session is disposed."));
      return owner.execute({command: {kind: "sheet.createFromRows", name, rows, ...(options === undefined ? {} : {options})},
        activateCreatedSheetAtEpoch: navigationEpoch, editAtSheetCreation: null, importedRowsClipboardEpoch: clipboardEpoch});
    },
    activateSheet: (sheetId: string) => select(sheetId, memory[sheetId] ?? createSelection({row: 0, col: 0})),
    select,
    tab: async (backwards = false) => {
      if (disposed) throw new Error("Workbook session is disposed.");
      if (editing) return null;
      const next = prepareWorkbookTabNavigation(snapshot, backwards);
      if (!("command" in next) || !next.command) {select(next.sheetId, next.selection); return null;}
      return owner.execute({command: next.command, expectedRevision: snapshot.workbook.revision,
        selectionCompletion: {epoch: navigationEpoch, target: {activeSheetId: next.sheetId, selection: next.selection}}});
    },
    navigate: (direction: WorkbookNavigationDirection, extend = false) => {
      if (disposed) throw new Error("Workbook session is disposed.");
      if (editing) return;
      if (!["up", "down", "left", "right"].includes(direction)) throw new RangeError("Invalid navigation direction.");
      const next = navigateWorkbookSelection(runtime.snapshot().sheet(selection.activeSheetId), selection.selection,
        direction, extend, navigationFocus?.selection === selection.selection ? navigationFocus.focus : undefined);
      if (next) select(selection.activeSheetId, next.selection, next.focus);
    },
    createTableFromReference: async (reference: string, hasHeaders: boolean, sheetId?: string): Promise<WorkbookCreateTableResult> => {
      if (disposed) throw new Error("Workbook session is disposed.");
      const prepared = prepareWorkbookTableCreation(snapshot, {reference, hasHeaders, ...(sheetId === undefined ? {} : {sheetId})});
      if (!prepared.ok) return prepared;
      const outcome = await owner.execute({command: prepared.command, selectCreatedTableAtEpoch: navigationEpoch, clipboardDismissalEpoch: clipboardEpoch});
      return ownData(outcome.status === "rejected" ? {ok: false as const, code: outcome.code} : {ok: true as const});
    },
    dispatchNamedRangeCommand: async (command: NamedRangeCommand, expectedRevision?: number): Promise<WorkbookNamedRangeCommandResult> => {
      if (disposed) throw new Error("Workbook session is disposed.");
      try {
        const captured = snapshot;
        expectedRevision = rebaseTransparentRevision({expectedRevision}).expectedRevision;
        if (expectedRevision !== undefined && (!Number.isSafeInteger(expectedRevision) || expectedRevision < 0)) return ownData({ok: false, code: "invalidReference"});
        if (expectedRevision !== undefined && expectedRevision !== captured.workbook.revision) return ownData({ok: false, code: "staleRevision"});
        const prepared = prepareWorkbookNamedRangeCommand(captured, ownData(command));
        if (!prepared.ok) return ownData(prepared);
        if (prepared.kind === "navigate") {
          const sheet = captured.workbook.sheets.find(sheet => sheet.id === prepared.sheetId);
          if (!sheet) return ownData({ok: false, code: "unknownSheet"});
          const overlayEpoch = clipboardEpoch;
          const result = session.goTo(formatWorkbookNamedRangeReference(sheet.name, prepared.range.start, prepared.range.end));
          if (result.ok && clipboardEpoch === overlayEpoch) session.dismissClipboardOverlay();
          return ownData(result.ok ? {ok: true, id: prepared.id} : {ok: false, code: result.code});
        }
        const outcome = await owner.execute({command: prepared.command, expectedRevision: captured.workbook.revision, namedRangeCommand: true});
        return ownData(outcome.status === "rejected" ? {ok: false, code: outcome.code} : {ok: true, ...(prepared.id ? {id: prepared.id} : {}), ...(expectedRevision === undefined ? {} : {revision: outcome.status === "committed" ? outcome.commit.after.revision : outcome.snapshot.revision})});
      } catch (error) {
        if (error instanceof CalculationLimitError) return ownData({ok: false, code: "calculationLimit"});
        if (error instanceof TypeError) return ownData({ok: false, code: "invalidReference"});
        throw error;
      }
    },
    commitNameBoxValue: async (value: string): Promise<WorkbookNameBoxCommitResult> => {
      if (disposed) throw new Error("Workbook session is disposed.");
      const submission = prepareWorkbookNameBoxSubmission(snapshot, value);
      if (submission.kind === "noop") return ownData({ok: true, mode: "noop"});
      if (submission.kind === "rejected") return ownData({ok: false, code: submission.code});
      if (submission.kind === "navigate") {
        const overlayEpoch = clipboardEpoch;
        const result = session.goTo(submission.reference);
        if (result.ok && overlayEpoch === clipboardEpoch) dismissClipboardOverlay();
        return ownData(result.ok ? {ok: true as const, mode: "goTo" as const} : {ok: false as const, code: result.code});
      }
      const outcome = await owner.execute({command: submission.command, defineNewName: true, nameBoxClipboardEpoch: clipboardEpoch});
      return ownData(outcome.status === "rejected" ? {ok: false as const, code: outcome.code} : {ok: true as const, mode: "defineNamedRange" as const});
    },
    selectVisibleCells: () => selectMatchingCells((workbook, sheetId, ranges) => workbook.visibleRanges(sheetId, ranges)),
    selectCellsByKind: (kind: WorkbookSpecialCellKind, options?: WorkbookSpecialCellOptions) =>
      selectMatchingCells((workbook, sheetId, ranges) => workbook.specialCellRanges(sheetId, ranges, kind, options)),
    selectEntire: (axis: "rows" | "columns") => {
      if (disposed) throw new Error("Workbook session is disposed.");
      if (axis !== "rows" && axis !== "columns") throw new RangeError("Invalid whole selection axis.");
      if (editing) return;
      const sheet = runtime.snapshot().sheet(selection.activeSheetId);
      const activeCell = selection.selection.activeCell;
      const last = selection.selection.ranges[selection.selection.ranges.length - 1];
      const ranges = selection.selection.ranges.map(range => resolveWholeArea(sheet, range,
        range.whole && range.whole !== axis ? "sheet" : axis));
      const focus = axis === "columns" ? {row: activeCell.row, col: last.end.col, axis: "none" as const}
        : {row: last.end.row, col: activeCell.col, axis: "none" as const};
      select(selection.activeSheetId, {activeCell, ranges}, focus);
    },
    selectAll: (): ReturnType<WorkbookSession["selectAll"]> => {
      if (disposed) throw new Error("Workbook session is disposed.");
      if (editing) return {ok: false, code: "editing"};
      const workbook = runtime.snapshot(), sheetId = selection.activeSheetId, activeCell = selection.selection.activeCell;
      const sheet = workbook.sheet(sheetId);
      try {
        const currentRegion = workbook.currentRegion(sheetId, activeCell);
        const region = currentRegion ? expandBoundsToMergedRegions(sheet, normalizeBounds(currentRegion)) : null;
        const ranges = selection.selection.ranges;
        const target = !region || region.topLeft.row === region.bottomRight.row && region.topLeft.col === region.bottomRight.col
          || ranges.length === 1 && (ranges[0].whole === "sheet" || areBoundsEqual(normalizeBounds(ranges[0]), region)) ? "sheet" : "region";
        const range = target === "sheet"
          ? resolveWholeArea(sheet, {start: {row: 0, col: 0}, end: {row: sheet.rows - 1, col: sheet.columns - 1}}, "sheet")
          : {start: region!.topLeft, end: region!.bottomRight};
        const focus = target === "sheet" ? {...activeCell, axis: "none" as const} : {
          row: activeCell.row === range.end.row && range.start.row !== range.end.row ? range.start.row : range.end.row,
          col: activeCell.col === range.end.col && range.start.col !== range.end.col ? range.start.col : range.end.col,
          axis: "none" as const,
        };
        select(sheetId, {activeCell, ranges: [range]}, focus);
        return {ok: true, target};
      } catch (error) {
        if (error instanceof CalculationLimitError) return {ok: false, code: "calculationLimit"};
        throw error;
      }
    },
    selectCurrentRegion: () => {
      if (disposed) throw new Error("Workbook session is disposed.");
      try {
        const range = runtime.snapshot().currentRegion(selection.activeSheetId, selection.selection.activeCell)
          ?? {start: selection.selection.activeCell, end: selection.selection.activeCell};
        return session.goTo(`${coordToLabel(range.start)}:${coordToLabel(range.end)}`);
      } catch (error) {
        if (error instanceof CalculationLimitError) return ownData({ok: false as const, code: "calculationLimit" as const});
        throw error;
      }
    },
    goToLastCell: () => {
      if (disposed) throw new Error("Workbook session is disposed.");
      try {
        const range = runtime.snapshot().usedRange(selection.activeSheetId);
        return range ? session.goTo(`${coordToLabel(range.end)}:${coordToLabel(range.end)}`) : ownData({ok: false as const, code: "noUsedCell" as const});
      } catch (error) {
        if (error instanceof CalculationLimitError) return ownData({ok: false as const, code: "calculationLimit" as const});
        throw error;
      }
    },
    replaceAndFindNext: (options: WorkbookSessionReplaceOptions, match?: ReplacementTarget) => replaceOne(options, match, true),
    replaceMatch: (match: ReplacementTarget, options: WorkbookSessionReplaceOptions) => replaceOne(options, match),
    replaceNext: (options: WorkbookSessionReplaceOptions) => replaceOne(options),
    replaceAll: async (options: WorkbookSessionReplaceOptions): Promise<WorkbookReplaceAllResult> => {
      if (disposed) throw new Error("Workbook session is disposed.");
      const outcome = await owner.execute({command: {kind: "workbook.batch", commands: []},
        replaceAll: {...options, sheetId: selection.activeSheetId, replaceAllOccurrences: true}});
      return ownData(outcome.status === "rejected" ? {ok: false as const, code: outcome.code}
        : {ok: true as const, replacementCount: outcome.replacementCount ?? 0});
    },
    findAll: (options: WorkbookSessionFindOptions) => {
      if (disposed) throw new Error("Workbook session is disposed.");
      return findWorkbookSessionCells(snapshot, options);
    },
    findNext: (options: WorkbookSessionFindOptions) => {
      if (disposed) throw new Error("Workbook session is disposed.");
      const result = findNextWorkbookSessionCell(snapshot, options);
      if (result.ok) session.selectFindMatch(result.match);
      return result;
    },
    selectFindMatch: (match: Pick<WorkbookFindMatch, "sheetId" | "row" | "col">) => {
      if (disposed) throw new Error("Workbook session is disposed.");
      const workbook = runtime.snapshot(), target = workbook.sheets.find(sheet => sheet.id === match?.sheetId && sheet.visibility === "visible");
      if (!target || !Number.isSafeInteger(match.row) || !Number.isSafeInteger(match.col)
        || match.row < 0 || match.col < 0 || match.row >= target.rows || match.col >= target.columns) return false;
      const sheet = workbook.sheet(target.id), coord = {row: match.row, col: match.col};
      const bounds = expandBoundsToMergedRegions(sheet, {topLeft: coord, bottomRight: coord});
      const next = selectWorkbookSessionRange(workbook.sheets, target.id,
        {activeCell: resolveMergeAnchor(sheet, coord), ranges: [{start: bounds.topLeft, end: bounds.bottomRight}]});
      const wasEditing = editing !== null; editing = null;
      applySelection(next, wasEditing);
      return true;
    },
    goTo: (input: string): WorkbookReferenceInputResult => {
      if (disposed) throw new Error("Workbook session is disposed.");
      const workbook = runtime.snapshot(), resolved = resolveWorkbookReferenceInput(workbook, selection.activeSheetId, input);
      if (!resolved.ok) return resolved;
      if (workbook.sheets.find(sheet => sheet.id === resolved.sheetId)?.visibility !== "visible")
        return ownData({ok: false, code: "unknownSheet"});
      const sheet = workbook.sheet(resolved.sheetId);
      const bounds = expandBoundsToMergedRegions(sheet, normalizeBounds(resolved.range));
      const range = {...resolved.range, whole: resolved.whole, start: bounds.topLeft, end: bounds.bottomRight};
      const next = selectWorkbookSessionRange(workbook.sheets, resolved.sheetId,
        {activeCell: resolveMergeAnchor(sheet, resolved.range.start), ranges: [range]});
      const label = getWorkbookGoToTargetLabel(workbook, selection.activeSheetId, input, resolved);
      const recentChanged = recentGoToTargets[0] !== label;
      if (recentChanged) recentGoToTargets = ownData([label, ...recentGoToTargets.filter(target => target !== label)].slice(0, 12));
      const wasEditing = editing !== null;
      editing = null;
      applySelection(next, wasEditing || recentChanged);
      return ownData({...resolved, range});
    },
    captureFormatPainter, cancelFormatPainter, paintFormats,
    copySelection, cutSelection, pasteClipboard, pasteSpecial, pasteSpecialDocuments, exportClipboardDocuments, pasteClipboardDocuments, clearClipboard, dismissClipboardOverlay,
    pasteText,
    execute: (input: WorkbookSessionCommand) => {
      let command: WorkbookSessionCommand;
      try {
        // Capture before reading the discriminator: callers may supply proxies
        // or accessors, and rejected input must not reach session state changes.
        command = ownData(input) as WorkbookSessionCommand;
        if (!command || typeof command !== "object" || Array.isArray(command) || typeof command.kind !== "string") throw new TypeError("Invalid session command.");
        if ("expectedRevision" in command) command = rebaseTransparentRevision(command);
      } catch {
        return Promise.resolve({status: "rejected" as const, code: "invalidCommand", message: "Expected a plain workbook session command."});
      }
      return command.kind === "session.selectPivotRegion" ? (() => {
        if (disposed) throw new Error("Workbook session is disposed.");
        try {
          const target = resolveWorkbookPivotSelection(snapshot, command);
          if (!target) return Promise.resolve({status: "rejected" as const, code: "unavailable", message: "The PivotTable selection is no longer available."});
          select(command.sheetId, target);
          return Promise.resolve({status: "unchanged" as const, snapshot: runtime.snapshot()});
        } catch (error) {
          if (error instanceof CalculationLimitError || error instanceof RangeError)
            return Promise.resolve({status: "rejected" as const, code: "invalidPivotSelection", message: "The PivotTable region cannot be selected."});
          throw error;
        }
      })() : command.kind === "session.openPivotChartReport" ? (() => {
      if (disposed) throw new Error("Workbook session is disposed.");
      if (command.expectedRevision !== runtime.snapshot().revision) return Promise.resolve({status: "rejected" as const, code: "staleRevision", message: "The workbook changed before the report could be opened."});
      const target = resolveWorkbookPivotChartReport(session.snapshot(), command);
      if (!target) return Promise.resolve({status: "rejected" as const, code: "stalePivotChart", message: "The PivotChart report is no longer available."});
      select(target.sheetId, createSelection(target.anchor));
      return Promise.resolve({status: "unchanged" as const, snapshot: runtime.snapshot()});
    })() : command.kind === "session.insertCutCells" ? command.shift === "down" || command.shift === "right"
      ? pasteClipboard(command.shift, "cut") : Promise.resolve({status: "rejected" as const, code: "invalidInsertCut", message: "Insert cut cells requires a down or right shift."})
      : command.kind === "session.insertCopiedCells" ? command.shift === "down" || command.shift === "right"
      ? pasteClipboard(command.shift, "copy") : Promise.resolve({status: "rejected" as const, code: "invalidInsertCopied", message: "Insert copied cells requires a down or right shift."})
      : command.kind === "session.pasteClipboard" ? pasteClipboard()
      : command.kind === "session.pasteSpecial" ? pasteSpecial(command.options)
      : command.kind === "session.pasteText" ? pasteText(command.text)
      : command.kind === "session.stepZoom" ? owner.execute({command: {kind: "sheet.setZoom", sheetId: command.sheetId,
        zoom: WORKSHEET_ZOOM_DEFAULT}, zoomStep: {delta: command.delta}})
      : command.kind === "session.duplicateSheet"
      ? duplicateSheet(command.sheetId, command.beforeSheetId)
      : (command.kind === "session.spliceTableColumns" || command.kind === "session.spliceTableRows") ? (() => {
        if (disposed) return Promise.reject(new Error("Workbook session is disposed."));
        if (!Number.isSafeInteger(command.expectedRevision) || command.expectedRevision < 0)
          return Promise.reject(new TypeError("Expected a valid table revision."));
        return owner.execute({tableStructureEdit: {command, epoch: navigationEpoch}, expectedRevision: command.expectedRevision, command: {
          kind: command.kind === "session.spliceTableRows" ? "table.spliceRows" : "table.spliceColumns", tableId: command.tableId, operation: command.operation, index: command.index, count: command.count}});
      })()
      : command.kind === "session.saveDataValidation" ? (() => {
        if (disposed) return Promise.reject(new Error("Workbook session is disposed."));
        if (editing) return Promise.resolve({status: "rejected" as const, code: "editingUnavailable", message: "Finish editing before changing data validation."});
        if (!Number.isSafeInteger(command.expectedRevision) || command.expectedRevision < 0) return Promise.reject(new TypeError("Expected a valid data validation revision."));
        if (command.operation?.kind !== "dataValidation.apply" && command.operation?.kind !== "dataValidation.clearRanges")
          return Promise.resolve({status: "rejected" as const, code: "invalidDataValidation", message: "Expected a data validation operation."});
        // Checked when the save runs, after commands queued before it.
        return owner.execute({expectedRevision: command.expectedRevision, command: command.operation});
      })()
      : command.kind === "session.removeDuplicates" ? (() => {
        if (disposed) return Promise.reject(new Error("Workbook session is disposed."));
        if (editing) return Promise.resolve({status: "rejected" as const, code: "editingUnavailable", message: "Finish editing before removing duplicates."});
        if (!Number.isSafeInteger(command.expectedRevision) || command.expectedRevision < 0) return Promise.reject(new TypeError("Expected a valid cleanup revision."));
        if (command.operation?.kind !== "range.removeDuplicates" && command.operation?.kind !== "table.removeDuplicates")
          return Promise.resolve({status: "rejected" as const, code: "invalidRemoveDuplicates", message: "Expected a duplicate removal operation."});
        return owner.execute({expectedRevision: command.expectedRevision, command: command.operation, duplicateRemovalEpoch: navigationEpoch, duplicateRemovalClipboardEpoch: clipboardEpoch});
      })()
      : command.kind === "session.trimWhitespace" ? (() => {
        if (disposed) return Promise.reject(new Error("Workbook session is disposed."));
        if (editing) return Promise.resolve({status: "rejected" as const, code: "editingUnavailable", message: "Whitespace cleanup is unavailable while editing a cell."});
        if (!Number.isSafeInteger(command.expectedRevision) || command.expectedRevision < 0) return Promise.reject(new TypeError("Expected a valid cleanup revision."));
        return owner.execute({expectedRevision: command.expectedRevision,
          command: {kind: "cells.trimWhitespace", sheetId: command.sheetId, ranges: command.ranges}});
      })()
      : command.kind === "session.groupSelection" || command.kind === "session.setOutlineCollapsed" || command.kind === "session.setOutlineLevel" ? (() => {
        if (disposed) return Promise.reject(new Error("Workbook session is disposed."));
        if (editing) return Promise.resolve({status: "rejected" as const, code: "editingUnavailable", message: "Outlines are unavailable while editing a cell."});
        if (command.kind !== "session.groupSelection" && (!Number.isSafeInteger(command.expectedRevision) || command.expectedRevision < 0))
          return Promise.reject(new TypeError("Expected a valid outline revision."));
        return owner.execute({command: {kind: "workbook.batch", commands: []},
          expectedRevision: command.kind === "session.groupSelection" ? undefined : command.expectedRevision,
          outline: {sheetId: command.kind === "session.groupSelection" ? selection.activeSheetId : command.sheetId,
            selection: selection.selection, command, epoch: command.kind === "session.groupSelection" || command.sheetId === selection.activeSheetId ? navigationEpoch : -1}});
      })()
      : command.kind === "session.setSelectedAxisVisibility" ? (() => {
        if (disposed) return Promise.reject(new Error("Workbook session is disposed."));
        if (editing) return Promise.resolve({status: "rejected" as const, code: "editingUnavailable", message: "Row and column visibility is unavailable while editing a cell."});
        return owner.execute({command: {kind: "workbook.batch", commands: []}, axisVisibility: {
          sheetId: selection.activeSheetId, selection: selection.selection, command, epoch: navigationEpoch}});
      })()
      : command.kind === "session.spliceSelection" || command.kind === "session.shiftSelectionCells" ? (() => {
        if (disposed) return Promise.reject(new Error("Workbook session is disposed."));
        if (editing) return Promise.resolve({status: "rejected" as const, code: "editingUnavailable", message: "Structural changes are unavailable while editing a cell."});
        return owner.execute({command: {kind: "workbook.batch", commands: []}, structuralSelection: {
          sheetId: selection.activeSheetId, selection: selection.selection, command, epoch: navigationEpoch, clipboardEpoch}});
      })()
      : command.kind === "session.fillSelection" ? fillSelection(command.options)
      : command.kind === "session.formatSelection" ? formatSelection(command.format)
      : command.kind === "session.clearSelection" ? clearSelection(command.mode)
      : command.kind === "session.toggleTextStyle" || command.kind === "session.stepDecimalPlaces" || command.kind === "session.stepFontSize" ? relativeFormatSelection(command)
      : command.kind === "session.setPivotMemberExpanded" || command.kind === "session.refreshPivot" || command.kind === "session.refreshAllPivots" || command.kind === "session.renamePivot" || command.kind === "session.deletePivot" || command.kind === "session.editPivotField" || command.kind === "session.patchPivotPresentation" || command.kind === "session.patchPivotMeasure" || command.kind === "session.editPivotItemFilter" || command.kind === "session.editPivotAxisFilter" || command.kind === "session.editPivotAxisPresentation" || command.kind === "session.editPivotGrouping" || command.kind === "session.editPivotManualGrouping" || command.kind === "session.movePivotReport" || command.kind === "session.duplicatePivotReport" || command.kind === "session.editPivotSource"
        ? Number.isSafeInteger(command.expectedRevision) && command.expectedRevision >= 0
          ? executePivotEditor(command)
          : Promise.reject(new TypeError("Expected a valid PivotTable revision."))
      : command.kind === "session.textToColumns" ? Number.isSafeInteger(command.expectedRevision) && command.expectedRevision >= 0
        ? owner.execute({expectedRevision: command.expectedRevision, command: {kind: "workbook.batch", commands: []},
          textToColumns: {command, epoch: navigationEpoch, clipboardEpoch}})
        : Promise.reject(new TypeError("Expected a valid Text to Columns revision."))
      : command.kind === "session.showPivotDetails" ? (() => {
        if (disposed) return Promise.reject(new Error("Workbook session is disposed."));
        if (editing) return Promise.resolve({status: "rejected" as const, code: "editingUnavailable", message: "Finish editing before showing PivotTable details."});
        if (!Number.isSafeInteger(command.expectedRevision) || command.expectedRevision < 0)
          return Promise.reject(new TypeError("Expected a valid PivotTable revision."));
        return owner.execute({expectedRevision: command.expectedRevision,
          command: {kind: "pivot.showDetails", sheetId: command.sheetId, cell: command.cell, sheetName: command.sheetName},
          activateCreatedSheetAtEpoch: navigationEpoch, editAtSheetCreation: null, detailsClipboardEpoch: clipboardEpoch});
      })()
      : command.kind === "session.insertPivot"
        ? Number.isSafeInteger(command.expectedRevision) && command.expectedRevision >= 0
          && (command.command?.kind === "pivot.create" || command.command?.kind === "pivot.createOnNewSheet")
          ? owner.execute({expectedRevision: command.expectedRevision, command: command.command,
            pivotInsertion: {sourceSheetId: command.sourceSheetId, epoch: navigationEpoch}})
          : Promise.reject(new TypeError("Expected a valid PivotTable insertion command and revision."))
      : command.kind === "session.setChartSource" || command.kind === "session.setChartSourceRange"
        || command.kind === "session.setChartSourceOrientation" || command.kind === "session.setChartCategorySource"
        ? Number.isSafeInteger(command.expectedRevision) && command.expectedRevision >= 0
          ? owner.execute({expectedRevision: command.expectedRevision, command: {kind: "workbook.batch", commands: []}, chartSource: command})
          : Promise.reject(new TypeError("Expected a valid chart source revision."))
      : command.kind === "session.setChartDataConfiguration" || command.kind === "session.addChartSeries" || command.kind === "session.moveChartSeries" || command.kind === "session.removeChartSeries"
        || command.kind === "session.setChartSeriesRange" || command.kind === "session.setChartSeriesName"
        ? Number.isSafeInteger(command.expectedRevision) && command.expectedRevision >= 0
          ? owner.execute({expectedRevision: command.expectedRevision, command: {kind: "workbook.batch", commands: []}, chartSeriesEdit: command})
          : Promise.reject(new TypeError("Expected a valid chart series revision."))
      : command.kind === "session.setChartCategoryColor" ? Number.isSafeInteger(command.expectedRevision) && command.expectedRevision >= 0
        ? owner.execute({expectedRevision: command.expectedRevision, command: {kind: "workbook.batch", commands: []}, chartCategoryColor: command})
        : Promise.reject(new TypeError("Expected a valid chart category revision."))
      : command.kind === "session.setChartType" ? Number.isSafeInteger(command.expectedRevision) && command.expectedRevision >= 0
        ? owner.execute({expectedRevision: command.expectedRevision, command: {kind: "workbook.batch", commands: []}, chartType: command})
        : Promise.reject(new TypeError("Expected a valid chart type revision."))
      : command.kind === "session.patchChartSeriesPresentation" ? Number.isSafeInteger(command.expectedRevision) && command.expectedRevision >= 0
        ? owner.execute({expectedRevision: command.expectedRevision, command: {kind: "workbook.batch", commands: []}, chartSeriesPresentation: command})
        : Promise.reject(new TypeError("Expected a valid chart series revision."))
      : command.kind === "session.patchChartPresentation" ? Number.isSafeInteger(command.expectedRevision) && command.expectedRevision >= 0
        ? owner.execute({expectedRevision: command.expectedRevision, command: {kind: "workbook.batch", commands: []}, chartPresentation: command})
        : Promise.reject(new TypeError("Expected a valid chart editor revision."))
      : command.kind === "session.selectSlicerMembers" ? Number.isSafeInteger(command.expectedRevision) && command.expectedRevision >= 0
        ? executeSlicerSelection(command)
        : Promise.reject(new TypeError("Expected a valid slicer revision."))
      : command.kind === "session.convertPivotChart" ? Number.isSafeInteger(command.expectedRevision) && command.expectedRevision >= 0
        ? owner.execute({expectedRevision: command.expectedRevision, command: {kind: "workbook.batch", commands: []}, pivotChartConversion: command})
        : Promise.reject(new TypeError("Expected a valid PivotChart revision."))
      : command.kind === "session.selectTimelineRange" ? Number.isSafeInteger(command.expectedRevision) && command.expectedRevision >= 0
        ? executeSlicerSelection(command)
        : Promise.reject(new TypeError("Expected a valid timeline revision."))
      : command.kind === "session.editSlicer" ? Number.isSafeInteger(command.expectedRevision) && command.expectedRevision >= 0
        ? owner.execute({expectedRevision: command.expectedRevision, command: {kind: "workbook.batch", commands: []}, slicerEditor: command})
        : Promise.reject(new TypeError("Expected a valid slicer editor revision."))
      : command.kind === "session.setSlicerAnchor" ? Number.isSafeInteger(command.expectedRevision) && command.expectedRevision >= 0
        ? owner.execute({expectedRevision: command.expectedRevision, command: {kind: "workbook.batch", commands: []}, slicerAnchor: command})
        : Promise.reject(new TypeError("Expected a valid slicer gesture revision."))
      : command.kind === "session.setImageAnchor" ? Number.isSafeInteger(command.expectedRevision) && command.expectedRevision >= 0
        ? owner.execute({expectedRevision: command.expectedRevision, command: {kind: "workbook.batch", commands: []}, imageAnchor: command})
        : Promise.reject(new TypeError("Expected a valid image gesture revision."))
      : command.kind === "session.setChartAnchor" ? Number.isSafeInteger(command.expectedRevision) && command.expectedRevision >= 0
        ? owner.execute({expectedRevision: command.expectedRevision, command: {kind: "workbook.batch", commands: []}, chartAnchor: command})
        : Promise.reject(new TypeError("Expected a valid chart gesture revision."))
      : command.kind === "session.insertSlicer" ? Number.isSafeInteger(command.expectedRevision) && command.expectedRevision >= 0
        ? owner.execute({expectedRevision: command.expectedRevision, selectCreatedObjectAtEpoch: navigationEpoch,
          command: {kind: "slicer.create", definition: command.definition}})
        : Promise.reject(new TypeError("Expected a valid slicer insertion revision."))
      : command.kind === "session.duplicateObject" ? Number.isSafeInteger(command.expectedRevision) && command.expectedRevision >= 0
        ? owner.execute({expectedRevision: command.expectedRevision, selectCreatedObjectAtEpoch: navigationEpoch,
          command: {kind: "object.duplicate", objectId: command.objectId}})
        : Promise.reject(new TypeError("Expected a valid object duplication revision."))
      : command.kind === "session.insertChart" ? Number.isSafeInteger(command.expectedRevision) && command.expectedRevision >= 0
        ? owner.execute({expectedRevision: command.expectedRevision, selectCreatedObjectAtEpoch: navigationEpoch,
          command: {kind: "chart.create", definition: command.definition}})
        : Promise.reject(new TypeError("Expected a valid chart insertion revision."))
      : command.kind === "session.confirmMerge" ? Number.isSafeInteger(command.expectedRevision) && command.expectedRevision >= 0
        ? owner.execute({expectedRevision: command.expectedRevision, clipboardDismissalEpoch: clipboardEpoch, command: {kind: "cells.merge", sheetId: command.sheetId, range: command.range, mode: command.mode, coveredContent: "discard"}})
        : Promise.reject(new TypeError("Expected a valid merge confirmation revision."))
      : command.kind === "session.autofill" ? Number.isSafeInteger(command.expectedRevision) && command.expectedRevision >= 0
        ? owner.execute({expectedRevision: command.expectedRevision, command: {kind: "workbook.batch", commands: []}, autofill: {command, epoch: navigationEpoch}})
        : Promise.reject(new TypeError("Expected a valid autofill revision."))
      : command.kind === "session.editPrintSettings" ? Number.isSafeInteger(command.expectedRevision) && command.expectedRevision >= 0
        ? owner.execute({expectedRevision: command.expectedRevision, command: {kind: "workbook.batch", commands: []}, printSettings: {command, epoch: navigationEpoch}})
        : Promise.reject(new TypeError("Expected a valid print settings revision."))
      : command.kind === "session.editProtection" ? Number.isSafeInteger(command.expectedRevision) && command.expectedRevision >= 0
        ? owner.execute({expectedRevision:command.expectedRevision,command:{kind:"workbook.batch",commands:[]},protection:{command,epoch:navigationEpoch}})
        : Promise.reject(new TypeError("Expected a valid protection revision."))
      : command.kind === "session.editNote" ? Number.isSafeInteger(command.expectedRevision) && command.expectedRevision >= 0
        ? owner.execute({expectedRevision:command.expectedRevision,command:{kind:"workbook.batch",commands:[]},note:{command,epoch:navigationEpoch}})
        : Promise.reject(new TypeError("Expected a valid note revision."))
      : command.kind === "session.editHyperlink" ? Number.isSafeInteger(command.expectedRevision) && command.expectedRevision >= 0
        ? owner.execute({expectedRevision: command.expectedRevision, command: {kind: "workbook.batch", commands: []}, hyperlink: {command, epoch: navigationEpoch}})
        : Promise.reject(new TypeError("Expected a valid hyperlink revision."))
      : command.kind === "session.borderPreset" ? applyBorderPreset(command.preset)
      : command.kind === "session.selectValidationListValue" ? owner.execute({command: {kind: "workbook.batch", commands: []}, validationList: command})
      : command.kind === "session.toggleCheckbox" ? owner.execute({command: {kind: "workbook.batch", commands: []}, checkbox: command, checkboxEpoch: navigationEpoch})
      : command.kind === "session.resizeTable"
        ? owner.execute({command: {kind: "workbook.batch", commands: []}, tableResize: command, tableResizeEpoch: navigationEpoch, clipboardDismissalEpoch: clipboardEpoch})
      : command.kind === "session.setRangeColumnFilter" || command.kind === "session.sortRangeColumn"
        ? owner.execute({command: {kind: "workbook.batch", commands: []}, rangeFilter: command, clipboardDismissalEpoch: clipboardEpoch})
      : command.kind === "session.sortTableColumns" || command.kind === "session.setTableColumnFilter" || command.kind === "session.sortTableColumn" || command.kind === "session.sortTableColumnByColor"
        ? owner.execute({command: {kind: "workbook.batch", commands: []}, tableFilter: command,
          clipboardDismissalEpoch: clipboardEpoch})
      : owner[command.kind === "pivot.refresh" || command.kind === "pivot.setDefinitions" || command.kind === "slicer.setSelection" ? "executeBackground" : "execute"]({command,
        clipboardDismissalEpoch: dismissesSubmittedClipboard(command) ? clipboardEpoch : undefined});
    },
    undo: () => moveHistory("undo"), redo: () => moveHistory("redo"), clearHistory: () => {pivotCommandQueue.cancel(); slicerCommandQueue.cancel(); return owner.clearHistory();},
    cancelHeaderAutoFit: () => {autoFitRequest++;},
    autoFitHeader: async (axis: "row" | "column", index: number, measure: WorkbookHeaderAutoFitResolver) => {
      const captured = snapshot, epoch = navigationEpoch, request = ++autoFitRequest;
      const sheet = captured.workbook.sheet(captured.activeSheetId);
      if ((axis !== "row" && axis !== "column") || !Number.isSafeInteger(index) || index < 0 || index >= (axis === "row" ? sheet.rows : sheet.columns))
        throw new RangeError("Invalid auto-fit header.");
      const canceled = () => disposed || editing !== null || !!snapshot.formatPainter || epoch !== navigationEpoch
        || request !== autoFitRequest || runtime.snapshot() !== captured.workbook;
      const unchanged = () => ({status: "unchanged" as const, snapshot: runtime.snapshot()});
      if (canceled()) return unchanged();
      const selected = getWorkbookHeaderResizeReadModel(captured)[axis];
      const bands = ownData(selected.some(band => index >= band.start && index <= band.end) ? selected : [{start: index, end: index}]);
      const writes = ownData(await measure({workbook: captured.workbook, sheetId: sheet.id, axis, bands, isCanceled: canceled}));
      if (canceled()) return unchanged();
      const seen = new Set<number>();
      for (const write of writes) {
        if (!Number.isSafeInteger(write.index) || !bands.some(band => write.index >= band.start && write.index <= band.end)
          || seen.has(write.index) || !Number.isFinite(write.size) || write.size <= 0 || write.size > Number.MAX_SAFE_INTEGER)
          throw new RangeError("Invalid auto-fit measurement.");
        seen.add(write.index);
      }
      return owner.execute({autoFitEpoch: epoch, autoFitRequest: request, expectedRevision: captured.workbook.revision,
        command: {kind: "sheet.setDimensions", sheetId: sheet.id, axis, writes}});
    },
    attachRowHeightResolver: (resolver: WorkbookRowHeightResolver) => runtime.attachRowHeightResolver(resolver),
    refreshRowHeights: () => runtime.refreshRowHeights(),
    cancelPendingCommands: () => {if (disposed) return false; const queued = pivotCommandQueue.cancel(), slicers = slicerCommandQueue.cancel(); const canceled = runtime.cancelPendingCommands(); if (slicers) publish(); return canceled || queued || slicers;},
    setFormulaFunctionPacks: (packs: readonly FormulaFunctionPack[]) => owner.execute({command: {kind: "workbook.batch", commands: []},
      formulaFunctions: captureWorkbookFormulaFunctionPacks(packs)}),
    subscribe: (listener: (snapshot: WorkbookSessionSnapshot) => void) => {
      if (disposed) throw new Error("Workbook session is disposed.");
      if (typeof listener !== "function") throw new TypeError("Expected a session listener.");
      listeners.add(listener);
      return () => {listeners.delete(listener);};
    },
    dispose: () => {
      if (disposed) return;
      pivotCommandQueue.cancel(); slicerCommandQueue.cancel();
      slicerCommandFeedback.clear();
      disposed = true; formatPainter = null; clipboard = null;
      for (const tracked of trackedTargets) tracked.target = null;
      trackedTargets.clear();
      unsubscribePending(); unsubscribeHistory(); unsubscribeWorkbook(); owner.dispose(); listeners.clear(); runtime.dispose();
      snapshot = Object.freeze({...snapshot, pendingCommandCount: 0, pendingSlicerSourceIds: pendingSlicerSourceIds(), slicerCommandFeedback: slicerCommandFeedback.read()});
    },
  });
  return session;
}

/** Preserve a newer copy while removing the outline submitted with these commands. */
function dismissesSubmittedClipboard(command: WorkbookSessionCommand): boolean {
  switch (command.kind) {
    case "workbook.rememberColor": case "workbook.setSettings":
    case "cells.merge": case "cells.unmerge":
    case "table.rename": case "table.removeDuplicates": case "table.sort":
    case "table.convertToRange": case "table.setStyle": case "table.setTotalsVisible": case "table.setColumnTotal": case "table.delete":
    case "sheet.create": case "sheet.duplicate": case "sheet.moveBefore": case "sheet.reorder":
    case "sheet.rename": case "sheet.setTabColor": case "sheet.setVisibility": case "sheet.delete":
    case "sheet.setFreeze": case "sheet.setGridlines": return true;
    case "filter.set": case "filter.remove": case "filter.reapply": return command.target?.kind === "range";
    case "workbook.batch": return Array.isArray(command.commands) && command.commands.length > 0
      && command.commands.every(item => item?.kind === "filter.remove" && item.target?.kind === "range");
    default: return false;
  }
}
