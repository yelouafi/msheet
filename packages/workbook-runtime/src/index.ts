// Development replacement surface. Storage, preparation and implementation
// classes deliberately remain package-private; consumer migration is ongoing.
export { createWorkbookRuntime, loadWorkbookRuntime } from "./create-workbook-runtime";
export type { WorkbookRuntime, WorkbookLoadOutcome } from "./create-workbook-runtime";
export type { WorkbookRuntimeOptions, WorkbookLoadOptions, WorkbookCommit, WorkbookCommandOutcome } from "./WorkbookRuntime";
export type { WorkbookCommand, SingleWorkbookCommand, WorkbookFilterTarget, PivotCreationSource, PivotSourceDefinition, DataValidationDefinition, ImageDefinition, ChartDefinition, SlicerCreationDefinition, SlicerPresentationDefinition } from "./commands";
export type { WorkbookSnapshot, WorkbookObjectSnapshot, WorkbookSheetSnapshot, WorkbookSheetDetails, WorkbookCellSnapshot,
  WorkbookCellEntry, WorkbookCellFormatSnapshot, WorkbookCellFormatEntry } from "./create-workbook-snapshot";
export type { ReversibleChange as WorkbookHistoryChange, CommitOrigin as WorkbookCommitOrigin } from "./internal/version-store";
export type { CommandRejection } from "./command-rejection";
export type { WorkbookValidationIssue } from "./validation-issue";
export type { CellAnnotationWrite } from "./features/cell-annotations";
export type { CellFormattingPatch } from "./model/authored-cell-format";
export type { WorkbookMergeOptions, WorkbookMergeAvailability } from "./read-workbook-merge";
export type { WorksheetProtectionDefinition } from "./features/sheet-protection";
export { CalculationLimitError } from "./model/calculation-limits";
export type { CalculationLimits } from "./model/calculation-limits";
export type { WorkbookDocument, WorkbookDocumentSheet, WorkbookDocumentCell, WorkbookDocumentResultCell } from "./workbook-document";

export type { SlicerMembersSnapshot, SlicerMemberSnapshot } from "./features/slicer-members";

export type { ChartRangeReference, ChartDataSource, ChartSeriesSpec, ChartSheetObjectSpec, ChartSheetObject } from "./model/chart";

export type { CellHyperlink } from "./model/cell";

export type { StaticNamedReference } from "./features/static-named-reference";

export type { WorkbookReferenceArea, WorkbookReferenceCells } from "./read-reference-cells";

export type { WorkbookChartData, WorkbookChartProjection, WorkbookChartCategory, WorkbookChartSeries, WorkbookChartSample, WorkbookChartCellReference } from "./model/chart-read";

export type { WorkbookStructuralChange } from "./model/structural-change";

export type { WorkbookSpecialCellKind, WorkbookSpecialCellValueType, WorkbookSpecialCellOptions } from "./read-special-cell-ranges";

export type { WorkbookFindOptions, WorkbookFindMatch } from "./read-find-cells";
