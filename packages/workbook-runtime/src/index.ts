export {axisSpans, AXIS_PASTE_EDGE_MESSAGE} from "./features/whole-axis-ranges";
export {captureWorkbookDocument} from "./capture-workbook-document";
// Development replacement surface. Storage, preparation and implementation
// classes deliberately remain package-private; consumer migration is ongoing.
export {captureWorkbookFormulaFunctionPacks, type WorkbookFormulaFunctionPacks} from "./captured-formula-function-packs";
/** Capture host numeric methods before deferring runtime or adapter creation. */
export {createOwnedNumericBackend as captureWorkbookNumericBackend} from "@msheet/core/numeric";
export type {WorkbookRangeCopySource} from "./range-copy-source";
export { createWorkbookRuntime, loadWorkbookRuntime, startLoadWorkbookRuntime, importWorkbookRuntime } from "./create-workbook-runtime";
export {prepareWorkbookImportLoad, prepareWorkbookLoad, preparedWorkbookLoadDocument, preparedWorkbookLoadReader, loadPreparedWorkbookRuntime} from "./create-workbook-runtime";
export type {WorkbookDocumentReader, WorkbookDocumentRecords} from "./workbook-document-reader";
export type {PreparedWorkbookLoad, WorkbookLoadMechanics, WorkbookLoadPreparationOutcome} from "./create-workbook-runtime";
export {validateWorkbookDocument, validateWorkbookDocumentReader} from "./validate-workbook-document";
export type { WorkbookRuntime, WorkbookLoadOutcome } from "./create-workbook-runtime";
export type { WorkbookLoadReport, WorkbookLoadReportSample, WorkbookResultAgreement } from "./load-report";
export type { WorkbookRuntimeOptions, WorkbookLoadOptions, WorkbookCommit, WorkbookCommandOutcome, WorkbookCommandSubmission } from "./WorkbookRuntime";
export type {WorkbookRowImportOptions} from "./features/row-import";
export type { WorkbookPasteSpecialOptions, WorkbookFillOptions, WorkbookCommand, SingleWorkbookCommand, WorkbookFilterTarget, PivotCreationSource, PivotSourceDefinition, DataValidationDefinition, ImageDefinition, ChartDefinition, SlicerCreationDefinition, SlicerPresentationDefinition } from "./commands";
export type {WorkbookPivotReport} from "./read-pivot-reports";
export type {WorkbookPivotEditorData} from "./read-pivot-editor";
export type { WorkbookSnapshot, WorkbookSerializationReadModel, WorkbookObjectSnapshot, WorkbookSheetSnapshot, WorkbookSheetDetails, WorkbookCellSnapshot,
  WorkbookCellLayoutFact, WorkbookCellEntry, WorkbookCellFormatSnapshot, WorkbookCellFormatEntry } from "./create-workbook-snapshot";
export type { ReversibleChange as WorkbookHistoryChange, CommitOrigin as WorkbookCommitOrigin } from "./internal/version-store";
export type { CommandRejection } from "./command-rejection";
export type { WorkbookValidationIssue } from "./validation-issue";
export type { CellAnnotationWrite } from "./features/cell-annotations";
export type { CellFormattingPatch } from "./model/authored-cell-format";
export type { WorkbookMergeOptions, WorkbookMergeAvailability } from "./read-workbook-merge";
export type { WorksheetProtectionDefinition } from "./features/sheet-protection";
export {createCalculationBudget, resolveCalculationLimits} from "./model/calculation-limits";
export type {CalculationBudget} from "./model/calculation-limits";
export { CalculationLimitError } from "./model/calculation-limits";
export { CALCULATION_SEMANTICS_VERSION } from "./model/calculation-semantics";
export type { CalculationLimits } from "./model/calculation-limits";
export type { WorkbookRecalculationInput, WorkbookImportDocument, WorkbookDocument, WorkbookDocumentSheet, WorkbookDocumentCell, WorkbookDocumentResultCell } from "./workbook-document";

export type { SlicerMembersSnapshot, SlicerMemberSnapshot } from "./features/slicer-members";

export type { ChartRangeReference, ChartDataSource, ChartSeriesSpec, ChartSheetObjectSpec, ChartSheetObject } from "./model/chart";

export type { CellHyperlink } from "./model/cell";

export type { StaticNamedReference } from "./features/static-named-reference";

export type { WorkbookReferenceArea, WorkbookReferenceCells } from "./read-reference-cells";

export type { WorkbookChartData, WorkbookChartProjection, WorkbookChartCategory, WorkbookChartSeries, WorkbookChartSample, WorkbookChartCellReference } from "./model/chart-read";

export type { WorkbookStructuralChange } from "./model/structural-change";

export type { WorkbookSpecialCellKind, WorkbookSpecialCellValueType, WorkbookSpecialCellOptions } from "./read-special-cell-ranges";

export type { WorkbookFindOptions, WorkbookFindMatch } from "./read-find-cells";

export type { WorkbookReplacementOptions, WorkbookFindReplacement } from "./read-find-replacements";
export type { WorkbookFormulaAssist } from "./read-formula-assist";
export type { WorkbookFormulaReferences } from "./read-formula-references";

export type {WorkbookChartSeriesDefinitions} from "./read-chart-series-definitions";

export type {WorkbookPivotSourceReadModel, WorkbookPivotSourceInput} from "./read-pivot-source";

export type {WorkbookPivotMembers} from "./read-pivot-members";
export {exportWorkbookRangeDocument, createWorkbookRangeDocumentImportTask, importWorkbookRangeDocument, importWorkbookRangeDocuments, type WorkbookRangeDocument, type WorkbookRangeDocumentExportOptions} from "./workbook-range-document";

export type {WorkbookDefinedNameValue} from "./read-defined-name-value";

export type {CommandIdentity as WorkbookCommandIdentity} from "./internal/version-store";

export type {WorkbookPreparationScheduler} from "./preparation-scheduler";
export type {WorkbookCellShiftQuery, WorkbookCellShiftAvailability} from "./cell-shift-availability";

export type {WorkbookCommandFeedback, WorkbookDuplicateRemovalResult} from "./command-feedback";

export type {WorkbookRowHeightResolver, WorkbookResolvedRowHeights, WorkbookAutomaticRowHeight} from "./row-height-resolver";

export type {WorkbookNonBlankCellFilter} from "./nonblank-cell-filter";

export {isCommittedWorkbookDocument} from "./internal/committed-document";

export {packAuthoredCellPages, authoredPageFormulaCoordinates} from "./authored-cell-pages";
export type {AuthoredCellPages, AuthoredGraphPage, AuthoredRecordPage} from "./authored-cell-pages";

export {concreteEffectiveFormat} from "./model/resolved-format";

export {chartUsesSourceIndex, chartSourceLineIdentity, chartSourceLineMatchesPoints, resolveChartSeriesSource, chartCategoryLineOrientation, resolveChartCategoryStyles, chartDataCategoryPoints, chartCategorySourceLine, chartRangeSourceBounds, dedupeChartCategoryLines} from "./chart-series-source";

export type {WorkbookOpenCheckpoints} from "./preparation-scheduler";

export {normalizeWorkbookRegionalSettings} from "./features/settings";
export type {WorkbookSettings} from "./model/workbook";

export type {WorkbookRuleFormulaRunsQuery, WorkbookRuleFormulaRun} from "./read-rule-formula-runs";

export {validationFormulaBasis} from "./features/validation-formula-basis";

export {readSheetFilteredRows, readSheetFilterMode} from "./read-sheet-filtered-rows";
