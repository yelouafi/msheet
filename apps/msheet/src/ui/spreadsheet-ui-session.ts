export type {WorkbookEditorReadModel} from "@msheet/session/runtime";
import type {ConditionalFormatPanelReadModel, WorkbookCellReadModel} from "@msheet/session/runtime";

export type ConditionalFormatRuleReadView =
  ConditionalFormatPanelReadModel["allRules"][number];
export type CellReadView = NonNullable<WorkbookCellReadModel["cell"]>;

export {
  DEFAULT_BORDER_COLOR,
  DEFAULT_BORDER_WIDTH,
  DEFAULT_CELL_FONT_SIZE,
  DEFAULT_COL_WIDTH,
  WORKSHEET_ZOOM_MIN,
  WORKSHEET_ZOOM_MAX,
  WORKSHEET_ZOOM_DEFAULT,
  WORKSHEET_ZOOM_STEP,
  DEFAULT_CUSTOM_FORMAT_PREVIEW_CELL,
  DEFAULT_SPREADSHEET_TABLE_STYLE_OPTIONS,
  DEFAULT_SPREADSHEET_PASTE_SPECIAL_OPTIONS,
  DISPLAY_FORMAT_PERCENT_VALUE,
  EMPTY_CELL_DISPLAY,
  MIN_ROW_HEIGHT,
  buildDateSerial,
  createBorderEdgeKey,
  createCellDisplayResolver,
  formatDisplayFormatPreview,
  formatCellDisplay,
  formatCellRange,
  formatCellValue,
  formatTemporalInput,
  getCellDisplayTextAlign,
  getCellDisplayTextColor,
  getCurrencyDisplayFormatValue,
  getDisplayFormatMenuSections,
  getDisplayFormatPreview,
  getDisplayFormatUiLabel,
  getOwnerCellForBorderEdge,
  getPreviewCellForDisplayFormat,
  getResolvedCurrencySymbol,
  getSerialDateParts,
  getSerialEntryDateParts,
  getSpreadsheetTableVisibleBounds,
  getSpreadsheetColumnLabel,
  getSpreadsheetSettingsPreview,
  isSpreadsheetTableHeaderRowVisible,
  isBorderEdgeInsideMergedRegion,
  isCustomDisplayFormatValue,
  normalizeBorderEdge,
  normalizeBounds,
  normalizeCellFontSize,
  normalizeDocumentColor,
  normalizeSpreadsheetPasteSpecialOptions,
  normalizeSpreadsheetTableStyleOptions,
  parseBorderEdgeKey,
  parseDelimitedText,
  sniffDelimiter,
  type DelimitedTextDelimiter,
  parseTextToColumnsRow,
  stepDisplayFormatDecimalPlaces,
  DelimitedTextParseError,
  SpreadsheetTextToColumnsParseError,
} from "@msheet/session/runtime";

export type {
  CellCoord,
  CellFormat,
  ConcreteCellFormat,
  CellFormatIconSet,
  CellWrapStyle,
  ChartSeriesStyle,
  ChartLineDashStyle,
  ChartMarkerShape,
  ChartRangeReference,
  ChartDataSource,
  ChartDataLabelsSpec,
  ChartDataOptions,
  ChartBlankCellMode,
  ChartAxisSpec,
  ChartAxisGroup,
  ChartLegendSpec,
  ChartSourceOrientation,
  ChartStyleSpec,
  ChartType,
  ConditionalFormatCellValueOperator,
  ConditionalFormatColorScaleStop,
  ConditionalFormatCondition,
  ConditionalFormatPivotScope,
  ConditionalFormatDataBarStop,
  ConditionalFormatIconSetId,
  ConditionalFormatIconSetThreshold,
  ConditionalFormatDateOperator,
  ConditionalFormatFormulaOperand,
  ConditionalFormatNumberOperand,
  ConditionalFormatRule,
  DataValidationComparisonOperator,
  DataValidationNumericMode,
  SpreadsheetTextToColumnsQuote,
  ConditionalFormatTextOperator,
  ConditionalFormatTextOperand,
  DataValidationSourceError,
  DataValidationSourceErrorCode,
  FilterHeaderColorOption,
  FilterMenuConditionDraft,
  FilterMenuConditionOperator,
  FilterMenuConditionRelation,
  FormulaAutocompleteResult,
  FormulaSignatureHelpResult,
  SelectionRange,
  SpreadsheetStatusBarReadModel,
  SpreadsheetPrintCommand,
  SpreadsheetPrintPageBreakItemReadModel,
  SpreadsheetPrintHeaderFooterFieldReadModel,
  SpreadsheetPrintScope,
  PrintMargins,
  PrintPaperSize,
  PrintScaling,
  WorksheetHeaderFooterField,
  WorksheetPrintSettings,
  SpreadsheetSettings,
  SpreadsheetTableTotalFunction,
  WorksheetColorTarget,
  WorksheetFilterSort,
} from "@msheet/session";
// Data colors owned by the chart and conditional-format packages (docs/ui-shell.md: data constants stay out of UI code).
export {CHART_COLOR_PALETTE_PRESETS, CHART_RENDER_COLORS, DEFAULT_CHART_MARKER_LINE_COLOR, DEFAULT_CHART_SERIES_COLORS, DEFAULT_COLOR_SCALE_MAX_COLOR, DEFAULT_COLOR_SCALE_MID_COLOR, DEFAULT_COLOR_SCALE_MIN_COLOR, DEFAULT_DATA_BAR_AXIS_COLOR, DEFAULT_DATA_BAR_COLOR, DEFAULT_DATA_BAR_NEGATIVE_COLOR, DEFAULT_HIGHLIGHT_FILL_COLOR, DEFAULT_HIGHLIGHT_TEXT_COLOR} from "@msheet/session/runtime";

export type { WorkbookGoToCommand, WorkbookGoToCommandResult, WorkbookGoToErrorCode, WorkbookGoToSpecialKind, WorkbookSpecialCellValueType } from "@msheet/session/runtime";

export type { WorkbookFindCommand, WorkbookFindCommandResult, WorkbookFindMatch, WorkbookSessionFindOptions, WorkbookSessionReplaceOptions } from "@msheet/session/runtime";

export type { WorkbookNameBoxCommitResult } from "@msheet/session/runtime";
export type { WorkbookSession, WorkbookSessionSnapshot } from "@msheet/session/runtime";
export {getWorkbookReferencePickReadModel, type WorkbookReferencePickCommitResult, type WorkbookReferencePickMode,
  type WorkbookReferencePickRequest, type WorkbookReferencePickSheetPolicy, type WorkbookReferencePickStyle} from "@msheet/session/runtime";
export { getWorkbookTableFilterColorsReadModel, getWorkbookTableFilterMenuReadModel, createWorkbookTableFilterConditionCommand, createWorkbookTableFilterSelectionCommand, type WorkbookTableFilterCommand } from "@msheet/session/runtime";

export {getWorkbookFilterMenuReadModel, getWorkbookFilterColorsReadModel, type WorkbookFilterCommand} from "@msheet/session/runtime";

export type {WorkbookClipboardReadModel} from "@msheet/session/runtime";

export {getWorkbookToolbarFillReadModel} from "@msheet/session/runtime";
export {getWorkbookFormulaBarReadModel} from "@msheet/session/runtime";
export {getWorkbookSheetTabsReadModel} from "@msheet/session/runtime";
export {getWorkbookSheetManagementReadModel} from "@msheet/session/runtime";
export {getWorkbookMoveCopySheetReadModel} from "@msheet/session/runtime";
export {getWorkbookToolbarFormattingReadModel, getWorkbookNumberFormatPreviewReadModel} from "@msheet/session/runtime";
export {getWorkbookFormatOptionsReadModel, getWorkbookFontSizeSteps, parseWorkbookFontSizeDraft, stepWorkbookFontSize, type WorkbookFontSizeDraft} from "@msheet/session/runtime";
export {getWorkbookToolbarBordersReadModel} from "@msheet/session/runtime";
export {getWorkbookToolbarMergeReadModel, type WorkbookConfirmedMergeCommand} from "@msheet/session/runtime";
export {getWorkbookToolbarSheetViewReadModel, createWorkbookSheetZoomCommand} from "@msheet/session/runtime";
export {getWorkbookToolbarClearReadModel} from "@msheet/session/runtime";
export {getWorkbookToolbarFilterReadModel} from "@msheet/session/runtime";

export {getWorkbookCreateTableReadModel} from "@msheet/session/runtime";

export {getWorkbookToolbarTableReadModel, getWorkbookTablePanelReadModel, resolveWorkbookTablePanelResize} from "@msheet/session/runtime";

export {executeWorkbookFindCommand} from "@msheet/session/runtime";

export {executeWorkbookGoToCommand, getWorkbookGoToReadModel} from "@msheet/session/runtime";

export {captureWorkbookConditionalFormatTarget, createWorkbookConditionalFormatEditor, type WorkbookConditionalFormatCapture} from "@msheet/session/runtime";

export {createWorkbookDataValidationEditor, getWorkbookDataValidationReadModel, type WorkbookDataValidationDialogReadModel} from "@msheet/session/runtime";
export type {WorkbookValidationFeedbackReadModel} from "@msheet/session/runtime";
export type {WorkbookChartReferenceDraft} from "@msheet/session/runtime";
export type {WorkbookChartReferenceHighlightSource} from "@msheet/session/runtime";
export {getWorkbookChartPanelReadModel, type WorkbookChartPanelReadModel} from "@msheet/session/runtime";
export {createWorkbookChartEditor} from "@msheet/session/runtime";

export {getWorkbookActivePivotReport, getWorkbookPivotEditorReadModel, type WorkbookPivotEditorReadModel, type WorkbookPivotEditorCommand} from "@msheet/session/runtime";

export {createWorkbookPivotInsertion, canInsertWorkbookPivot} from "@msheet/session/runtime";

export {getWorkbookPivotValueCalculationReadModel} from "@msheet/session/runtime";

export {getWorkbookPivotItemFilterReadModel} from "@msheet/session/runtime";

export {getWorkbookPivotAxisFilterReadModel, type WorkbookPivotAxisFilterEdit} from "@msheet/session/runtime";

export {getWorkbookPivotAxisPresentationReadModel} from "@msheet/session/runtime";

export {getWorkbookPivotManualGroupingReadModel} from "@msheet/session/runtime";

export type {WorkbookSlicerSelectionCommand} from "@msheet/session/runtime";

export {getWorkbookSlicerEditorReadModel, type WorkbookSlicerEditorReadModel, type WorkbookSlicerEditorCommand} from "@msheet/session/runtime";

export {getWorkbookSelectedSlicerId} from "@msheet/session/runtime";

export type {WorkbookTimelineRangeCommand} from "@msheet/session/runtime";

export {getWorkbookPivotChartFieldsReadModel, type WorkbookOpenPivotChartReportCommand} from "@msheet/session/runtime";

export {getWorkbookHyperlinkReadModel, getWorkbookHyperlinkDestination} from "@msheet/session/runtime";
export type {WorkbookHyperlinkCommand} from "@msheet/session/runtime";

export {getWorkbookPrintReadModel, getWorkbookPrintControlsReadModel, createWorkbookPrintSettingsCommand} from "@msheet/session/runtime";
export {getWorkbookPasteSpecialReadModel} from "@msheet/session/runtime";
export {getWorkbookStructuralReadModel, type WorkbookSpliceSelectionCommand} from "@msheet/session/runtime";

export {getWorkbookOutlineReadModel, type WorkbookSessionCommand} from "@msheet/session/runtime";

export type {WorkbookOutlineCommand} from "@msheet/session/runtime";
export type {WorkbookContextMenuReadModel, WorkbookContextMenuItem} from "@msheet/session/runtime";

export {getWorkbookTrimWhitespaceReadModel} from "@msheet/session/runtime";

export {getWorkbookCellShiftReadModel, type WorkbookCellShiftSelectionCommand} from "@msheet/session/runtime";

export {getWorkbookNamedRangeManagerReadModel, getWorkbookNamedRangeSelectionReference} from "@msheet/session/runtime";

export {getWorkbookRemoveDuplicatesReadModel, type WorkbookRemoveDuplicatesCommand, type WorkbookRemoveDuplicatesInput} from "@msheet/session/runtime";

export {getWorkbookObjectDuplicationReadModel, getWorkbookObjectDuplicationDisabledReason} from "@msheet/session/runtime";

export {getWorkbookDelimitedTextExportReadModel, WORKBOOK_DELIMITED_TEXT_MAX_LENGTH, WORKBOOK_DELIMITED_TEXT_MAX_FIELDS} from "@msheet/session/runtime";
export {getWorkbookDelimitedTextImportPreview, type WorkbookRowImportOptions} from "@msheet/session/runtime";

export {getWorkbookTextToColumnsAvailability, getWorkbookTextToColumnsDisabledReason, getWorkbookTextToColumnsReadModel, type WorkbookTextToColumnsInput, type WorkbookTextToColumnsCommand, type WorkbookTextToColumnsError} from "@msheet/session/runtime";

export {getWorkbookCommandCatalogReadModel, type WorkbookCommandCatalogItem} from "@msheet/session/runtime";

export {getWorkbookCellShiftDialogReadModel, type WorkbookCellShiftDialogOptionId} from "@msheet/session/runtime";

export {getWorkbookFormatPainterReadModel} from "@msheet/session/runtime";

export {getWorkbookStatusBarReadModel} from "@msheet/session/runtime";

export {getWorkbookFormulaSuggestionsReadModel} from "@msheet/session/runtime";

export {getWorkbookPivotNumericGroupingReadModel} from "@msheet/session/runtime";
export {getWorkbookPivotFieldHeaderReadModels, getWorkbookPivotFieldMenuReadModel, getWorkbookPivotFieldMenuLocation} from "@msheet/session/runtime";

export {getWorkbookPivotFieldDragReadModel, type WorkbookPivotFieldDragSource} from "@msheet/session/runtime";

export {getWorkbookPivotReportFilterHeaders, getWorkbookPivotReportFilterMenu, isWorkbookPivotReportFilterSelectionCurrent} from "@msheet/session/runtime";

export type {HyperlinkAuthoringDraft, HyperlinkErrorCode, HyperlinkTargetKind, WorkbookHyperlinkReadModel} from "@msheet/session/runtime";

export type {NamedRangeCommand, NamedRangeErrorCode, NamedRangeItemReadModel, NamedRangeListFilter, NamedRangeListSort} from "@msheet/session/runtime";

export type {WorkbookConditionalFormatReferenceDraft} from "@msheet/session/runtime";

export type {ConditionalFormatPanelReadModel, ConditionalFormatPivotScopeReadModel, ConditionalFormatRuleCommand} from "@msheet/session/runtime";

export type {DataValidationCommand, WorkbookDataValidationEditorResult, WorkbookRangeTargetTracker} from "@msheet/session/runtime";

export type {ChartEditorAxisKey, ChartEditorDisplayOptionsPatch, ChartEditorSeriesRangeTarget, ChartEditorSeriesNameInput} from "@msheet/session/runtime";

/** Host adapter shape for the existing conditional-format color picker. */
export type SpreadsheetCustomColorCommand = {kind: "rememberCustomColor"; color: string};

export {getWorkbookNoteReadModel, type WorkbookNoteCommand, type WorkbookNoteDraft} from "@msheet/session/runtime";

export {WORKBOOK_PROTECTION_PERMISSIONS, getWorkbookProtectionReadModel, getWorkbookCellLockReadModel, createWorkbookProtectionCommand, type WorkbookProtectionPermissions, type WorkbookProtectionChange, type WorkbookProtectionCommand} from "@msheet/session/runtime";

export {getWorkbookColorThemeReadModel, createWorkbookColorThemeCommand, createWorkbookColorThemeEditor} from "@msheet/session/runtime";
export type {WorkbookColorPickerReadModel, ColorSpec, ColorTheme, ColorThemeSlot} from "@msheet/session/runtime";

export {createWorkbookPanelCommandQueue} from "@msheet/session/runtime";
