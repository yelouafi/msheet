import { type BorderEdgePatch, type CellCoord, type CellData, type CellFormat, type CellFormatPatch, type CellHyperlink, type CellRangeSnapshot, type CellValue, type CellValueInputFallback, type CellWrite, type CellWriteBase, type CellWriteResult, type ChartDataOptions, type ChartDataSource, type ChartRangeReference, type ChartSheetObjectSpec, type ColumnStructuralTableOverride, type ColumnWidthWrite, type ConditionalFormatNormalizationOptions, type ConditionalFormatPivotScope, type ConditionalFormatRule, type ConditionalFormatRuleInput, type CreateChartSheetObjectOptions, type CreatePivotChartSheetObjectOptions, type CreatePivotSlicerSheetObjectOptions, type CreatePivotTableInput, type CreateSpreadsheetTableOptions, type DataValidationBooleanRuleInput, type DataValidationCheckResult, type DataValidationCustomFormulaRuleInput, type DataValidationError, type DataValidationListRuleInput, type DataValidationListSource, type DataValidationNumericMode, type DataValidationNumericRuleInput, type DataValidationOperand, type DataValidationRule, type DataValidationSourceResolution, type DataValidationWarning, type DateOrderPreference, type DefinedNameFormulaInput, type DeletedTableColumnInvalidation, type DocumentMutationOptions, type DocumentSnapshot, type FormulaFunctionPack, FormulaFunctionRegistry, type FormulaLanguageSetting, type FormulaPivotDataRequest, type FormulaRecalcPlan, type Listener, type MergeCommandResult, type MergeInfo, type MergeSelectionMode, type NamedRange, type NamedRangeInput, type NamedRangeScope, type NumericBackend, type ParseCellInputOptions, type PersistedState, type PersistenceAdapter, type PivotComputationExecutor, type PivotComputationTaskHandle, type PivotDataQuery, type PivotDataQueryResult, type PivotDefinition, type PivotDrillThroughResult, type PivotGeneratedCellMatch, type PivotRangeSource, type PivotRefreshPolicy, type PivotSlicerMutationResult, type PivotSlicerMutationTask, type PivotSource, type PivotSourceDirtiness, type PivotSourceFieldKind, type PivotSourceId, type PivotSourceUpdateResult, type PivotTableDestination, type PivotTableId, PivotTableOrchestrator, type PivotTableRefreshAllResult, type PivotTableRefreshAllTask, type PivotTableRefreshResult, type PivotTableRefreshTask, type PivotTableResultState, type PivotTableResultWindow, type PivotTableResultWindowQuery, type PivotTimelineLevel, type PreparedCellInputBatch, type PreparedCellInputBatchTask, type RectBounds, type ResolveRangeChartDataOptions, type ResolvedChartData, type ResolvedChartSeries, type ResolvedPivotSource, type RowStructuralEditKind, type RowStructuralTableOverride, type SelectionRange, type SheetBorderEdgePatch, type SheetObject, type SheetObjectAnchor, type SheetObjectAnchorInput, type SpreadsheetDocumentState, type SpreadsheetFindMatch, type SpreadsheetFindNextResult, type SpreadsheetFindOptions, type SpreadsheetGoToResult, type SpreadsheetPivotTable, type SpreadsheetRangeRemoveDuplicatesOptions, type SpreadsheetRangeRemoveDuplicatesResult, type SpreadsheetSettings, type SpreadsheetSpecialCellKind, type SpreadsheetSpecialCellOptions, type SpreadsheetTable, type SpreadsheetTableColumn, type SpreadsheetTableFilter, type SpreadsheetTableInput, type SpreadsheetTableRemoveDuplicatesResult, type SpreadsheetTableSortKey, type SpreadsheetTableSortResult, type SpreadsheetTableStyleOptions, type SpreadsheetTableTotalFunction, type SpreadsheetTrimWhitespaceResult, type StructuralEdit, type TableAutoExpansionCandidate, type TableAutoExpansionCellEdit, type TableAutoExpansionPlan, type TableBodyRowMetrics, type TableCalculatedColumnCellEdit, type TableColumnRename, type WorkbookCellDeleteShift, type WorkbookCellInsertShift, type WorkbookDocument, type WorkbookFillOptions, type WorkbookFillResult, type WorkbookRangeFillMetadataPlan, type Worksheet, type WorksheetColorTarget, type WorksheetCurrentRegionWithinCellLimitResult, type WorksheetFilter, type WorksheetFilterCriterion, type WorksheetFilterSort, type WorksheetFilterTarget, type WorksheetOutlineAxis, type WorksheetOutlineGroup, type WorksheetPrintSettings, type WorksheetProtection, type WorksheetVisibility, type WriteCellsOptions } from "./workbook-kernel-shared";
import type { ResolvedBubbleChartDefinition } from "./bubble-chart-data-resolver";
import type {
  WorkbookRangeDeleteCellsInput,
  WorkbookRangeDeleteCellsResult,
  WorkbookRangeMoveBundleInput,
  WorkbookRangeMoveBundleResult,
  WorkbookRangePlacementBundleInput,
  WorkbookRangePlacementBundleResult,
} from "./range-move-bundle";
import type { WorkbookRuntimeIdentity } from "./workbook-kernel-shared";
import type { WorkbookHistoryCheckpoint } from "./history-checkpoint";
import type { GeneratedIdReservation } from "./generated-id";
import type {
  CellShiftDeleteMutationPlan,
  StructuredReferenceOwnerIndex,
} from "./projected-structured-reference-mutation";
export interface WorkbookKernelContext {
  readonly runtimeIdentity: WorkbookRuntimeIdentity;
  state: SpreadsheetDocumentState;
  persistence: PersistenceAdapter | null;
  readonly onListenerError: (error: unknown) => void;
  listeners: Set<Listener>;
  sheetCounter: number;
  tableCounter: number;
  readonly pivotOrchestrator: PivotTableOrchestrator;
  readonly numericBackend: NumericBackend;
  locale: string | undefined;
  functionLanguage: FormulaLanguageSetting;
  dateOrderPreference: DateOrderPreference;
  decimalSeparator: string;
  thousandsSeparator: string;
  currencySymbol: string;
  workbookName: string | undefined;
  customColors: string[];
  readonly hasConfiguredLocale: boolean;
  readonly hasConfiguredFunctionLanguage: boolean;
  readonly hasConfiguredDateOrderPreference: boolean;
  readonly hasConfiguredDecimalSeparator: boolean;
  readonly hasConfiguredThousandsSeparator: boolean;
  readonly hasConfiguredCurrencySymbol: boolean;
  readonly includeDefaultFormulaFunctionPacks: boolean;
  formulaFunctionPacks: readonly FormulaFunctionPack[];
  formulaFunctionRegistry: FormulaFunctionRegistry;
  formulaRecalcPlan: FormulaRecalcPlan;
  nextBorderWriteOrder: number;
  conditionalFormatCounter: number;
  dataValidationCounter: number;
  sheetObjectCounter: number;
  runtimeRevision: number;
  structuredReferenceOwnerIndexCache: {
    document: SpreadsheetDocumentState;
    functionRegistry: FormulaFunctionRegistry;
    revision: number;
    value: StructuredReferenceOwnerIndex;
  } | null;
  readonly deleteCellsAvailabilityCache: Map<string, boolean>;
  deleteCellsAvailabilityCacheDocument: SpreadsheetDocumentState | null;
  deleteCellsAvailabilityCacheRevision: number;
  defaultGridRows: number;
  defaultGridCols: number;
  readonly pivotComputationExecutor: PivotComputationExecutor;
  readonly pivotComputationTasks: Map<PivotTableId, Set<PivotComputationTaskHandle>>;
  subscribe(listener: Listener): () => void;
  getState(): SpreadsheetDocumentState;
  getRuntimeRevision(): number;
  getRuntimeIdentity(): WorkbookRuntimeIdentity;
  createDocumentSnapshot(): DocumentSnapshot;
  createCellSnapshot(sheetId: string, row: number, col: number): CellData | undefined;
  createCellRangeSnapshot(sheetId: string, range: SelectionRange): CellRangeSnapshot;
  captureDocumentHistoryCheckpoint(): WorkbookHistoryCheckpoint;
  captureCellHistoryCheckpoint(sheetId: string, row: number, col: number): WorkbookHistoryCheckpoint;
  captureCellRangeHistoryCheckpoint(sheetId: string, range: SelectionRange): WorkbookHistoryCheckpoint;
  restoreHistoryCheckpoint(checkpoint: WorkbookHistoryCheckpoint): boolean;
  canUseCellSnapshotHistory(sheetId: string): boolean;
  canUseCellRangeSnapshotHistory(sheetId: string): boolean;
  restoreCellSnapshot(sheetId: string, row: number, col: number, snapshot: CellData | undefined): boolean;
  restoreCellRangeSnapshot(snapshot: CellRangeSnapshot): boolean;
  createWorkbookDocument(): WorkbookDocument;
  createPersistedState(): PersistedState;
  updateDocument(action: (document: SpreadsheetDocumentState) => void, options?: DocumentMutationOptions): void;
  collectPivotSourceDirtiness(options: DocumentMutationOptions): PivotSourceDirtiness | null;
  ensureGridSize(rows: number, cols: number): boolean;
  getSheetGridSize(sheetId: string): { rows: number; cols: number };
  ensureSheetGridSize(sheetId: string, rows: number, cols: number): boolean;
  expandSheetGridSizeInDocument(document: SpreadsheetDocumentState, sheetId: string, rows: number, cols: number): boolean;
  getDataValidationRules(sheetId: string): DataValidationRule[];
  getDataValidationRule(sheetId: string, coord: CellCoord): DataValidationRule | null;
  getDataValidationRuleReadModel(rule: DataValidationRule): DataValidationRule;
  getDataValidationResult(sheetId: string, coord: CellCoord, input: string, candidate?: CellData, validationDocument?: SpreadsheetDocumentState, validationNow?: any): DataValidationCheckResult;
  resolveDataValidationSource(source: DataValidationListSource, worksheetId?: string | null): DataValidationSourceResolution;
  addListDataValidationRule(sheetId: string, input: DataValidationListRuleInput): string | null;
  addBooleanDataValidationRule(sheetId: string, input: DataValidationBooleanRuleInput): string | null;
  addNumericDataValidationRule(sheetId: string, input: DataValidationNumericRuleInput): string | null;
  addCustomFormulaDataValidationRule(sheetId: string, input: DataValidationCustomFormulaRuleInput): string | null;
  parseDataValidationNumericOperand(input: DataValidationOperand | number | string | undefined, mode?: DataValidationNumericMode): DataValidationOperand | null;
  parseDataValidationFormulaOperand(input: string, formulaMode?: "user" | "canonical"): DataValidationOperand | null;
  clearDataValidationRules(sheetId: string, ranges: readonly SelectionRange[]): boolean;
  replaceDataValidationRules(sheetId: string, targetRanges: readonly SelectionRange[], rules: readonly DataValidationRule[]): boolean;
  replaceDataValidationRangeBundle(input: {
    source?: { sheetId: string; ranges: readonly SelectionRange[] };
    target: {
      sheetId: string;
      ranges: readonly SelectionRange[];
      rules: readonly DataValidationRule[];
    };
  }): boolean;
  rewriteDataValidationFormulaReferencesForMove(input: {
    sourceSheetName: string;
    targetSheetName: string;
    sourceStart: CellCoord;
    sourceEnd: CellCoord;
    targetStart: CellCoord;
    skipSheetId?: string;
    skipRanges?: readonly SelectionRange[];
  }): boolean;
  rewriteConditionalFormatFormulaReferencesForMove(input: {
    sourceSheetName: string;
    targetSheetName: string;
    sourceStart: CellCoord;
    sourceEnd: CellCoord;
    targetStart: CellCoord;
    skipSheetId?: string;
    skipRanges?: readonly SelectionRange[];
  }): boolean;
  setCellInput(sheetId: string, row: number, col: number, input: string): CellWriteResult;
  setCellHyperlink(sheetId: string, row: number, col: number, hyperlink: CellHyperlink): boolean;
  removeCellHyperlink(sheetId: string, row: number, col: number): boolean;
  parseCellInput(input: string, options?: ParseCellInputOptions): CellData;
  hasDataValidationFormulaOperand(condition: Extract<DataValidationRule["condition"], { kind: "number" }>): boolean;
  createDataValidationPreviewDocument(sheetId: string, coord: CellCoord, candidate: CellData, validationNow: Date): SpreadsheetDocumentState;
  resolveValuePasteInput(displayText: string, fallback: CellValueInputFallback | undefined): string;
  createDataValidationWriteCandidates(entries: readonly CellWrite[], validationNow: Date): {
  candidates: Map<string, CellData>;
  document?: SpreadsheetDocumentState;
  } | null;
  createDataValidationWriteCandidate(write: Exclude<CellWrite, { kind: "format" }>, previous?: CellData): CellData;
  fillRange(sheetId: string, range: SelectionRange, options: WorkbookFillOptions): WorkbookFillResult;
  writeRangeFill(
    sheetId: string,
    writes: Iterable<CellWrite>,
    metadataPlan: WorkbookRangeFillMetadataPlan,
    options?: WriteCellsOptions,
  ): WorkbookFillResult;
  moveRangeBundle(input: WorkbookRangeMoveBundleInput): WorkbookRangeMoveBundleResult;
  placeRangeBundle(input: WorkbookRangePlacementBundleInput): WorkbookRangePlacementBundleResult;
  deleteRangeCells(input: WorkbookRangeDeleteCellsInput): WorkbookRangeDeleteCellsResult;
  writeCells(writes: Iterable<CellWrite>, options?: WriteCellsOptions): CellWriteResult;
  writeCellsWithBorderEdges(
    writes: Iterable<CellWrite>,
    options: WriteCellsOptions,
    borderEdgePatches: readonly SheetBorderEdgePatch[],
    rangeStoreClearPlan?: {
      clearConditionalFormats: boolean;
      clearDataValidation: boolean;
      ranges: readonly SelectionRange[];
      sheetId: string;
    },
    plannedGridExpansion?: {
      cols: number;
      rows: number;
      sheetId: string;
    },
  ): CellWriteResult;
  createPreparedCellInputBatchTask(sheetId: string, start: CellCoord, batch: PreparedCellInputBatch): PreparedCellInputBatchTask;
  writePreparedCellInputBatch(sheetId: string, start: CellCoord, batch: PreparedCellInputBatch): CellWriteResult;
  getPreparedCellInputMutationOptions(sheetId: string, bounds: RectBounds, batch: PreparedCellInputBatch): DocumentMutationOptions;
  canUsePreparedCellInputFastPath(sheetId: string, start: CellCoord, batch: PreparedCellInputBatch): boolean;
  clearCells(sheetId: string, coords: Iterable<CellCoord>): CellWriteResult;
  preflightRangeBundleClear(
    sheetId: string,
    coords: Iterable<CellCoord>,
    borderEdgePatches: readonly BorderEdgePatch[],
  ): CellWriteResult;
  clearRangeBundle(
    sheetId: string,
    coords: Iterable<CellCoord>,
    ranges: readonly SelectionRange[],
    borderEdgePatches: readonly BorderEdgePatch[],
    options?: WriteCellsOptions,
  ): CellWriteResult;
  clearRangeFormattingBundle(
    sheetId: string,
    coords: Iterable<CellCoord>,
    ranges: readonly SelectionRange[],
    borderEdgePatches: readonly BorderEdgePatch[],
  ): CellWriteResult;
  formatCells(sheetId: string, coords: Iterable<CellCoord>, format: Partial<CellFormat>): CellWriteResult;
  formatCellPatches(sheetId: string, patches: Iterable<CellFormatPatch>): CellWriteResult;
  addConditionalFormatRule(sheetId: string, input: Omit<ConditionalFormatRuleInput, "id"> & { id?: string }): string | null;
  updateConditionalFormatRule(sheetId: string, ruleId: string, input: Omit<ConditionalFormatRuleInput, "id" | "priority">): boolean;
  deleteConditionalFormatRule(sheetId: string, ruleId: string): boolean;
  clearConditionalFormatRules(sheetId: string): boolean;
  clearConditionalFormatRulesInRanges(sheetId: string, ranges: SelectionRange[]): boolean;
  moveConditionalFormatRule(sheetId: string, ruleId: string, direction: "up" | "down"): boolean;
  duplicateConditionalFormatRule(sheetId: string, ruleId: string): string | null;
  patchBorderEdges(sheetId: string, patches: Iterable<BorderEdgePatch>): CellWriteResult;
  getBorderEdgePatchTargets(entries: readonly SheetBorderEdgePatch[]): Array<{ sheetId: string; row: number; col: number }>;
  applyBorderEdgePatches(document: SpreadsheetDocumentState, entries: readonly SheetBorderEdgePatch[]): void;
  getSheetObject(objectId: string): SheetObject | undefined;
  getSheetObjects(sheetId?: string): SheetObject[];
  createPivotSlicerSheetObject(sheetId: string, options: CreatePivotSlicerSheetObjectOptions): SheetObject | null;
  createPivotTimelineSheetObject(sheetId: string, options: Omit<CreatePivotSlicerSheetObjectOptions, "presentation">): SheetObject | null;
  setPivotTimelineLevel(objectId: string, level: PivotTimelineLevel): SheetObject | null;
  setPivotSlicerSelection(objectId: string, selectedMemberKeys: readonly string[] | null): SheetObject | null;
  setPivotSlicerSelectionAsync(objectId: string, selectedMemberKeys: readonly string[] | null): PivotSlicerMutationTask;
  setPivotSlicerConnections(objectId: string, pivotTableIds: readonly string[]): SheetObject | null;
  setPivotSlicerConnectionsAsync(objectId: string, pivotTableIds: readonly string[]): PivotSlicerMutationTask;
  createCompletedPivotSlicerMutationTask(result: PivotSlicerMutationResult): PivotSlicerMutationTask;
  createChartSheetObject(sheetId: string, options: CreateChartSheetObjectOptions): SheetObject | null;
  createPivotChartSheetObject(sheetId: string, options: CreatePivotChartSheetObjectOptions): SheetObject | null;
  updateChartSpec(objectId: string, spec: ChartSheetObjectSpec): SheetObject | null;
  updateChartSource(objectId: string, source: ChartDataSource | undefined): SheetObject | null;
  getResolvedBubbleChartDefinition(objectId: string): ResolvedBubbleChartDefinition | null;
  getResolvedChartData(objectId: string, dataOptionsOverride?: ChartDataOptions): ResolvedChartData | null;
  updateSheetObjectAnchor(objectId: string, anchor: SheetObjectAnchor | SheetObjectAnchorInput): SheetObject | null;
  updateSheetObjectZIndex(objectId: string, zIndex: number): SheetObject | null;
  duplicateSheetObject(objectId: string): SheetObject | null;
  removeSheetObject(objectId: string): boolean;
  addSheet(): string;
  duplicateSheet(sheetId: string, targetIndex?: number): string | null;
  moveSheet(sheetId: string, targetIndex: number): boolean;
  getSheetVisibility(sheetId: string): WorksheetVisibility | null;
  setSheetVisibility(sheetId: string, visibility: WorksheetVisibility): boolean;
  getSheetGridlinesVisibility(sheetId: string): boolean | null;
  setSheetGridlinesVisibility(sheetId: string, showGridlines: boolean): boolean;
  getSheetTabColor(sheetId: string): string | null | undefined;
  setSheetTabColor(sheetId: string, color?: string): boolean;
  removeSheet(sheetId: string): boolean;
  renameSheet(sheetId: string, name: string): boolean;
  defineNamedRange(name: string, input: NamedRangeInput): boolean;
  defineNamedFormula(name: string, input: DefinedNameFormulaInput): boolean;
  removeNamedRange(name: string, scope?: NamedRangeScope): boolean;
  renameNamedRange(name: string, nextName: string, scope?: NamedRangeScope): boolean;
  createTable(input: SpreadsheetTableInput): SpreadsheetTable | null;
  createTableFromRange(sheetId: string, bounds: RectBounds, options?: CreateSpreadsheetTableOptions): SpreadsheetTable | null;
  resizeTable(tableIdOrName: string, bounds: RectBounds): SpreadsheetTable | null;
  setTableTotalRow(tableIdOrName: string, showTotals: boolean): SpreadsheetTable | null;
  setTableColumnTotal(tableIdOrName: string, columnIdOrIndex: string | number, totalFunction: SpreadsheetTableTotalFunction): SpreadsheetTable | null;
  setTableStyleOptions(tableIdOrName: string, options: Partial<SpreadsheetTableStyleOptions>): SpreadsheetTable | null;
  renameTable(tableIdOrName: string, name: string): boolean;
  removeTable(tableIdOrName: string): boolean;
  insertTableRows(tableIdOrName: string, startBodyRowIndex: number, count?: number): SpreadsheetTable | null;
  deleteTableRows(tableIdOrName: string, startBodyRowIndex: number, count?: number): SpreadsheetTable | null;
  canTrimWhitespaceInRanges(sheetId: string, ranges: readonly SelectionRange[]): boolean;
  trimWhitespaceInRanges(sheetId: string, ranges: readonly SelectionRange[]): SpreadsheetTrimWhitespaceResult | null;
  canRemoveDuplicatesFromRange(sheetId: string, range: SelectionRange, columnIndexes: readonly number[], options?: SpreadsheetRangeRemoveDuplicatesOptions): boolean;
  removeDuplicatesFromRange(sheetId: string, range: SelectionRange, columnIndexes: readonly number[], options?: SpreadsheetRangeRemoveDuplicatesOptions): SpreadsheetRangeRemoveDuplicatesResult | null;
  removeTableDuplicates(tableIdOrName: string, columnIndexes: readonly number[]): SpreadsheetTableRemoveDuplicatesResult | null;
  sortTableByColumns(tableIdOrName: string, sortKeys: readonly SpreadsheetTableSortKey[]): SpreadsheetTableSortResult | null;
  insertTableColumns(tableIdOrName: string, startColumnIndex: number, count?: number): SpreadsheetTable | null;
  deleteTableColumns(tableIdOrName: string, startColumnIndex: number, count?: number): SpreadsheetTable | null;
  getTable(tableIdOrName: string): SpreadsheetTable | undefined;
  getTables(): Record<string, SpreadsheetTable>;
  resolvePivotSource(source: PivotSource): ResolvedPivotSource;
  addPivotSource(source: PivotSource, resolvedSource?: ResolvedPivotSource): PivotSource | null;
  getPivotSource(sourceId: PivotSourceId): PivotSource | undefined;
  getPivotSources(): Record<PivotSourceId, PivotSource>;
  getCachedResolvedPivotSource(sourceId: PivotSourceId): ResolvedPivotSource | undefined;
  updatePivotSource(source: PivotSource): PivotSourceUpdateResult;
  setPivotSourceRefreshPolicy(sourceId: PivotSourceId, refreshPolicy: PivotRefreshPolicy): PivotSource | null;
  removePivotSource(sourceId: PivotSourceId): boolean;
  createPivotTable(input: CreatePivotTableInput): PivotTableRefreshResult;
  getPivotTable(pivotTableIdOrName: string): SpreadsheetPivotTable | undefined;
  getPivotTables(): Record<PivotTableId, SpreadsheetPivotTable>;
  getPivotTableResultState(pivotTableIdOrName: string): PivotTableResultState | undefined;
  isPivotTableComputing(pivotTableIdOrName: string): boolean;
  cancelPivotTableComputation(pivotTableIdOrName: string): boolean;
  getPivotTableResultWindow(pivotTableIdOrName: string, query?: PivotTableResultWindowQuery): PivotTableResultWindow | undefined;
  getPivotTableData(pivotTableIdOrName: string, query: PivotDataQuery): PivotDataQueryResult;
  getPivotTableDataAtCell(sheetId: string, row: number, col: number, query: PivotDataQuery): PivotDataQueryResult;
  getPivotTableDetailsAtCell(sheetId: string, row: number, col: number): PivotDrillThroughResult;
  canShowPivotTableDetailsAtCell(sheetId: string, row: number, col: number): boolean;
  getPivotGeneratedCell(sheetId: string, row: number, col: number): PivotGeneratedCellMatch | null;
  getConditionalFormatPivotScopeAtCell(sheetId: string, row: number, col: number): ConditionalFormatPivotScope | null;
  refreshPivotTable(pivotTableIdOrName: string): PivotTableRefreshResult;
  refreshAllPivotTables(): PivotTableRefreshAllResult;
  refreshAllPivotTablesAsync(): PivotTableRefreshAllTask;
  refreshPivotTableAsync(pivotTableIdOrName: string): PivotTableRefreshTask;
  updatePivotTableDefinition(pivotTableIdOrName: string, definition: PivotDefinition): PivotTableRefreshResult;
  updatePivotTableDefinitionAsync(pivotTableIdOrName: string, definition: PivotDefinition): PivotTableRefreshTask;
  registerPivotComputationTask(pivotTableIds: readonly PivotTableId[], task: PivotComputationTaskHandle): void;
  movePivotTable(pivotTableIdOrName: string, destination: PivotTableDestination): PivotTableRefreshResult;
  duplicatePivotTable(pivotTableIdOrName: string, destination: PivotTableDestination): PivotTableRefreshResult;
  renamePivotTable(pivotTableIdOrName: string, name: string): boolean;
  removePivotTable(pivotTableIdOrName: string): boolean;
  canMergeRange(sheetId: string, bounds: RectBounds, mode?: MergeSelectionMode): MergeCommandResult;
  mergeRange(sheetId: string, bounds: RectBounds, mode?: MergeSelectionMode): MergeCommandResult;
  hasMergeInRange(sheetId: string, bounds: RectBounds): boolean;
  splitRange(sheetId: string, bounds: RectBounds): boolean;
  setColumnWidth(sheetId: string, col: number, width: number): void;
  setColumnWidths(sheetId: string, writes: Iterable<ColumnWidthWrite>): boolean;
  setRowHeight(sheetId: string, row: number, height: number): void;
  setFreezePanes(sheetId: string, frozenRows: number, frozenColumns: number): boolean;
  getOutlineGroups(sheetId: string, axis: WorksheetOutlineAxis): WorksheetOutlineGroup[];
  canGroupRows(sheetId: string, startRow: number, count?: number): boolean;
  canGroupColumns(sheetId: string, startCol: number, count?: number): boolean;
  groupRows(sheetId: string, startRow: number, count?: number): boolean;
  groupColumns(sheetId: string, startCol: number, count?: number): boolean;
  canUngroupRows(sheetId: string, startRow: number, count?: number): boolean;
  canUngroupColumns(sheetId: string, startCol: number, count?: number): boolean;
  ungroupRows(sheetId: string, startRow: number, count?: number): boolean;
  ungroupColumns(sheetId: string, startCol: number, count?: number): boolean;
  setOutlineGroupCollapsed(sheetId: string, axis: WorksheetOutlineAxis, groupId: string, collapsed: boolean): boolean;
  setOutlineLevel(sheetId: string, axis: WorksheetOutlineAxis, level: number): boolean;
  hideRows(sheetId: string, startRow: number, count?: number): boolean;
  showRows(sheetId: string, startRow: number, count?: number): boolean;
  hideColumns(sheetId: string, startCol: number, count?: number): boolean;
  showColumns(sheetId: string, startCol: number, count?: number): boolean;
  isRowHidden(sheetId: string, row: number): boolean;
  isRowManuallyHidden(sheetId: string, row: number): boolean;
  isRowFiltered(sheetId: string, row: number): boolean;
  getEffectiveHiddenRows(sheetId: string): Record<number, boolean>;
  getEffectiveHiddenColumns(sheetId: string): Record<number, boolean>;
  setFilteredRows(sheetId: string, rows: Iterable<number> | Record<number, boolean>): boolean;
  clearFilteredRows(sheetId: string): boolean;
  applyRangeFilter(sheetId: string, bounds: RectBounds, criteria: Record<number, WorksheetFilterCriterion>): boolean;
  applyFilterTarget(target: WorksheetFilterTarget, bounds: RectBounds, criteria: Record<number, WorksheetFilterCriterion>): boolean;
  clearRangeFilters(sheetId: string): boolean;
  clearFilterTarget(target: WorksheetFilterTarget): boolean;
  setFilterColumnCriterion(sheetId: string, col: number, criterion: WorksheetFilterCriterion): boolean;
  setFilterTargetColumnCriterion(target: WorksheetFilterTarget, col: number, criterion: WorksheetFilterCriterion): boolean;
  clearFilterColumnCriterion(sheetId: string, col: number): boolean;
  clearFilterTargetColumnCriterion(target: WorksheetFilterTarget, col: number): boolean;
  sortFilterByColumn(sheetId: string, sortCol: number, order?: "asc" | "desc"): boolean;
  sortFilterTargetByColumn(target: WorksheetFilterTarget, sortCol: number, order?: "asc" | "desc"): boolean;
  sortFilterByColor(sheetId: string, sortCol: number, target: WorksheetColorTarget, color?: string): boolean;
  sortFilterTargetByColor(filterTarget: WorksheetFilterTarget, sortCol: number, target: WorksheetColorTarget, color?: string): boolean;
  sortRangeByColumn(sheetId: string, bounds: RectBounds, sortCol: number, order?: "asc" | "desc"): boolean;
  sortRangeByColor(sheetId: string, bounds: RectBounds, sortCol: number, target: WorksheetColorTarget, color?: string): boolean;
  reapplyRangeFilters(sheetId: string): boolean;
  reapplyFilterTarget(target: WorksheetFilterTarget): boolean;
  applyTableFilter(target: Extract<WorksheetFilterTarget, { kind: "table" }>, criteria: Record<number, WorksheetFilterCriterion>): boolean;
  clearTableFilter(target: Extract<WorksheetFilterTarget, { kind: "table" }>): boolean;
  sortTableByColumn(target: Extract<WorksheetFilterTarget, { kind: "table" }>, sortCol: number, order?: "asc" | "desc"): boolean;
  sortTableByValueKeys(target: Extract<WorksheetFilterTarget, { kind: "table" }>, sortKeys: readonly SpreadsheetTableSortKey[]): SpreadsheetTableSortResult | null;
  sortTableByColor(filterTarget: Extract<WorksheetFilterTarget, { kind: "table" }>, sortCol: number, target: WorksheetColorTarget, color?: string): boolean;
  isColumnHidden(sheetId: string, col: number): boolean;
  canInsertRows(sheetId: string, startRow: number, count?: number): boolean;
  insertRows(sheetId: string, startRow: number, count?: number): boolean;
  canDeleteRows(sheetId: string, startRow: number, count?: number): boolean;
  deleteRows(sheetId: string, startRow: number, count?: number): boolean;
  canInsertColumns(sheetId: string, startCol: number, count?: number): boolean;
  insertColumns(sheetId: string, startCol: number, count?: number): boolean;
  canDeleteColumns(sheetId: string, startCol: number, count?: number): boolean;
  deleteColumns(sheetId: string, startCol: number, count?: number): boolean;
  canInsertCells(sheetId: string, range: SelectionRange, shift: WorkbookCellInsertShift): boolean;
  insertCells(sheetId: string, range: SelectionRange, shift: WorkbookCellInsertShift): boolean;
  canDeleteCells(sheetId: string, range: SelectionRange, shift: WorkbookCellDeleteShift): boolean;
  deleteCells(sheetId: string, range: SelectionRange, shift: WorkbookCellDeleteShift): boolean;
  getSheet(sheetId: string): Worksheet | undefined;
  getWorksheetPrintSettings(sheetId: string): WorksheetPrintSettings | null;
  setWorksheetPrintSettings(sheetId: string, settings: Partial<WorksheetPrintSettings>): boolean;
  getWorksheetProtection(sheetId: string): WorksheetProtection | null;
  setWorksheetProtection(sheetId: string, protection: (
    Omit<Partial<WorksheetProtection>, "permissions">
    & { permissions?: Partial<WorksheetProtection["permissions"]> }
  ) | null): boolean;
  getCellProtection(sheetId: string, coord: CellCoord): { locked: boolean; hiddenFormula: boolean } | null;
  setCellProtection(sheetId: string, coords: Iterable<CellCoord>, protection: Partial<{ locked: boolean; hiddenFormula: boolean }> | null): CellWriteResult;
  getResolvedCoord(sheetId: string, coord: CellCoord): CellCoord;
  getMergeInfo(sheetId: string, coord: CellCoord): MergeInfo | null;
  getExpandedBounds(sheetId: string, bounds: RectBounds): RectBounds;
  getCurrentRegion(sheetId: string, coord: CellCoord): RectBounds | null;
  getCurrentRegionWithinCellLimit(sheetId: string, coord: CellCoord, maxCells: number): WorksheetCurrentRegionWithinCellLimitResult;
  getUsedRange(sheetId: string): RectBounds | null;
  getLastUsedCell(sheetId: string): CellCoord | null;
  findCellsByKind(sheetId: string, bounds: RectBounds, kind: SpreadsheetSpecialCellKind, options?: SpreadsheetSpecialCellOptions): SelectionRange[];
  findVisibleCells(sheetId: string, bounds: RectBounds): SelectionRange[];
  getCellData(sheetId: string, row: number, col: number): CellData | undefined;
  getPivotGeneratedCellData(sheetId: string, row: number, col: number): CellData | undefined;
  hasPivotGeneratedRegionIntersection(sheetId: string, bounds: RectBounds): boolean;
  getCellWriteValidationInput(write: CellWrite): string | null;
  createDataValidationError(sheetId: string, coord: CellCoord, result: DataValidationCheckResult, validationDocument?: SpreadsheetDocumentState): DataValidationError;
  createDataValidationWarning(sheetId: string, coord: CellCoord, result: DataValidationCheckResult, validationDocument?: SpreadsheetDocumentState): DataValidationWarning;
  rejectProtectedPivotCellWrites(targets: Iterable<Pick<CellWriteBase, "sheetId" | "row" | "col">>): CellWriteResult | null;
  getNamedRange(name: string, worksheetId?: string | null): NamedRange | undefined;
  getNamedRangeByStorageKey(storageKey: string): NamedRange | undefined;
  getNamedRanges(): Record<string, NamedRange>;
  evaluateDefinedNameValue(storageKey: string, contextSheetId?: string, contextCell?: CellCoord): CellValue | undefined;
  resolveGoToTarget(input: string, activeSheetId?: string): SpreadsheetGoToResult;
  findCells(options: SpreadsheetFindOptions): SpreadsheetFindMatch[];
  findNextCell(options: SpreadsheetFindOptions): SpreadsheetFindNextResult;
  notify(): void;
  invalidateDeletePlanningCaches(): void;
  normalizeStructuralCount(count: number): number | null;
  createCellShiftStructuralEdit(sheetId: string, range: SelectionRange, kind: RowStructuralEditKind, shift: WorkbookCellInsertShift | WorkbookCellDeleteShift): StructuralEdit | null;
  createProjectedStructuredReferenceMutationPlan(
    edit: StructuralEdit,
  ): CellShiftDeleteMutationPlan | null;
  getStructuralLaneRelation(bounds: RectBounds, edit: StructuralEdit): "outside" | "contained" | "partial";
  isBoundsAffectedByStructuralEdit(bounds: RectBounds, edit: StructuralEdit): boolean;
  canApplyCellShiftStructuralEdit(edit: StructuralEdit, structuredReferencePlan?: CellShiftDeleteMutationPlan): boolean;
  normalizeFreezePaneCount(count: number, limit: number): number;
  applyCellShiftStructuralEdit(
    edit: StructuralEdit,
    options?: {
      refreshAutomaticPivotSources?: boolean;
      structuredReferencePlan?: CellShiftDeleteMutationPlan;
    },
  ): boolean;
  applyRowStructuralEdit(sheetId: string, startRow: number, count: number, kind: RowStructuralEditKind, tableOverride?: RowStructuralTableOverride): boolean;
  applyColumnStructuralEdit(sheetId: string, startCol: number, count: number, kind: RowStructuralEditKind, tableOverride?: ColumnStructuralTableOverride): boolean;
  createRowStructuralEdit(sheetId: string, startRow: number, count: number, kind: RowStructuralEditKind): StructuralEdit | null;
  createColumnStructuralEdit(sheetId: string, startCol: number, count: number, kind: RowStructuralEditKind): StructuralEdit | null;
  canApplyRowStructuralEdit(edit: StructuralEdit, tableOverride?: RowStructuralTableOverride): boolean;
  canApplyColumnStructuralEdit(edit: StructuralEdit, tableOverride?: ColumnStructuralTableOverride): boolean;
  canApplyPivotStructuralEdit(edit: StructuralEdit): boolean;
  transformPivotTablesForStructuralEdit(pivotTables: Record<PivotTableId, SpreadsheetPivotTable>, edit: StructuralEdit): Record<PivotTableId, SpreadsheetPivotTable>;
  transformPivotResultStatesForStructuralEdit(pivotTables: Record<PivotTableId, SpreadsheetPivotTable>, edit: StructuralEdit): Map<PivotTableId, PivotTableResultState>;
  transformPivotSourcesForStructuralEdit(pivotSources: Record<PivotSourceId, PivotSource>, currentTables: Record<string, SpreadsheetTable>, nextTables: Record<string, SpreadsheetTable>, edit: StructuralEdit): Record<PivotSourceId, PivotSource>;
  transformPivotRangeSourceForStructuralEdit(source: PivotRangeSource, edit: StructuralEdit): PivotRangeSource | null;
  nextPivotRangeFieldId(sourceId: PivotSourceId, usedFieldIds: ReadonlySet<string>): string;
  invalidatesPivotSourceBindings(nextPivotSources: Record<PivotSourceId, PivotSource>, nextTables: Record<string, SpreadsheetTable>): boolean;
  transformTablesForRowStructuralEdit(tables: Record<string, SpreadsheetTable>, edit: StructuralEdit, tableOverride?: RowStructuralTableOverride): Record<string, SpreadsheetTable>;
  transformCalculatedFormulaOverridesForRowStructuralEdit(table: SpreadsheetTable, columnIndex: number, overrides: SpreadsheetTableColumn["calculatedFormulaOverrides"], edit: StructuralEdit): SpreadsheetTableColumn["calculatedFormulaOverrides"];
  transformTableBoundsForRowStructuralEdit(bounds: RectBounds, edit: StructuralEdit): RectBounds | null;
  transformStructuralRowIndex(index: number, edit: StructuralEdit): number | null;
  projectStructuralRowRange(start: number, end: number, edit: StructuralEdit): { start: number; end: number } | null;
  transformTablesForColumnStructuralEdit(tables: Record<string, SpreadsheetTable>, sheets: Record<string, Worksheet>, edit: StructuralEdit, tableOverride?: ColumnStructuralTableOverride): Record<string, SpreadsheetTable>;
  transformTableColumnsForColumnStructuralEdit(sheet: Worksheet, table: SpreadsheetTable, currentBounds: RectBounds, nextBounds: RectBounds, edit: StructuralEdit): SpreadsheetTableColumn[];
  transformTableFilterForColumnStructuralEdit(filter: SpreadsheetTableFilter | undefined, bounds: RectBounds, edit: StructuralEdit): SpreadsheetTableFilter | undefined;
  transformTableBoundsForColumnStructuralEdit(bounds: RectBounds, edit: StructuralEdit): RectBounds | null;
  transformStructuralColumnIndex(index: number, edit: StructuralEdit): number | null;
  projectStructuralColumnRange(start: number, end: number, edit: StructuralEdit): { start: number; end: number } | null;
  nextTableColumnId(usedIds: Set<string>): string;
  getDeletedTableColumnInvalidationsForColumnStructuralEdit(tables: Record<string, SpreadsheetTable>, edit: StructuralEdit): DeletedTableColumnInvalidation[];
  tablesOverlap(tables: Record<string, SpreadsheetTable>): boolean;
  nextSheetId(): string;
  nextTableId(): string;
  nextDefaultTableName(): string;
  normalizeTableBounds(start: CellCoord, end: CellCoord): RectBounds | null;
  getTableBodyRowMetrics(table: SpreadsheetTable): TableBodyRowMetrics;
  normalizeTableDuplicateColumnIndexes(table: SpreadsheetTable, columnIndexes: readonly number[]): number[];
  normalizeRangeDuplicateColumnIndexes(bounds: RectBounds, columnIndexes: readonly number[]): number[];
  normalizeTrimWhitespaceRanges(sheetId: string, ranges: readonly SelectionRange[]): SelectionRange[] | null;
  isDurableLiteralTextCell(cell: CellData | undefined): cell is CellData & {
  value: string;
  };
  trimOrdinarySpaces(text: string): string;
  getRangeRemoveDuplicatesRowPlan(sheet: Worksheet, bounds: RectBounds, dataStartRow: number, columnIndexes: readonly number[]): { duplicateRows: number[]; keepRows: number[] };
  getTableRemoveDuplicatesRowPlan(sheet: Worksheet, table: SpreadsheetTable, columnIndexes: readonly number[]): { duplicateRows: number[]; keepRows: number[] };
  getTableRemoveDuplicatesRowKey(sheet: Worksheet, table: SpreadsheetTable, row: number, columnIndexes: readonly number[]): string;
  getRemoveDuplicatesValueKey(value: CellValue): string;
  applyTableRemoveDuplicatesRows(document: SpreadsheetDocumentState, table: SpreadsheetTable, keepRows: readonly number[], nextBounds: RectBounds): void;
  applyRangeRemoveDuplicatesRows(document: SpreadsheetDocumentState, sheetId: string, bounds: RectBounds, dataStartRow: number, keepRows: readonly number[]): void;
  projectRemoveDuplicatesCalculatedFormulaOverrides(overrides: SpreadsheetTableColumn["calculatedFormulaOverrides"], keepRows: readonly number[], bodyStartRow: number): SpreadsheetTableColumn["calculatedFormulaOverrides"];
  getTableColumnNames(sheet: Worksheet, bounds: RectBounds, hasHeaders: boolean): string[];
  findHeaderTableForCoord(tables: Record<string, SpreadsheetTable>, sheetId: string, coord: CellCoord): SpreadsheetTable | undefined;
  getSyncedTableHeaderColumns(sheet: Worksheet, table: SpreadsheetTable): { columns: SpreadsheetTableColumn[]; renames: TableColumnRename[] };
  rewriteTableColumnReferences(document: SpreadsheetDocumentState, table: SpreadsheetTable, renames: readonly TableColumnRename[]): void;
  rewriteDeletedTableColumnReferences(document: SpreadsheetDocumentState, invalidations: readonly DeletedTableColumnInvalidation[]): void;
  rewriteDataValidationFormulaConditions(worksheet: Worksheet, rewriteFormula: (formula: string, rule: DataValidationRule) => string): void;
  syncTableCellWriteMutations(document: SpreadsheetDocumentState, headerSyncTargets: readonly { sheetId: string; coord: CellCoord }[], autoExpansionTargets: readonly TableAutoExpansionCellEdit[], syncFormulaPlan?: any): void;
  syncTableAutoExpansionForCellEdits(document: SpreadsheetDocumentState, edits: readonly TableAutoExpansionCellEdit[], syncFormulaPlan?: any): Set<string>;
  findTableAutoExpansionCandidate(tables: Record<string, SpreadsheetTable>, originalBounds: ReadonlyMap<string, RectBounds>, sheetId: string, coord: CellCoord): TableAutoExpansionCandidate | null;
  getTableAutoExpansionBounds(plan: TableAutoExpansionPlan): RectBounds | null;
  applyTableAutoExpansionBounds(document: SpreadsheetDocumentState, table: SpreadsheetTable, bounds: RectBounds, syncFormulaPlan?: any): boolean;
  applyTableAutoExpansionFollowers(document: SpreadsheetDocumentState, tableIds: ReadonlySet<string>, syncFormulaPlan?: any): void;
  syncTableHeaderForCellEdit(document: SpreadsheetDocumentState, sheetId: string, coord: CellCoord, syncFormulaPlan?: any): boolean;
  findDataBodyTableForCoord(tables: Record<string, SpreadsheetTable>, sheetId: string, coord: CellCoord): { table: SpreadsheetTable; columnIndex: number; bodyBounds: RectBounds } | null;
  normalizeTableCalculatedFormulaForTopBodyRow(input: string, sourceRow: number, bodyStartRow: number): string;
  getTableCalculatedFormulaForRow(column: SpreadsheetTableColumn, row: number, bodyStartRow: number): string | null;
  applyTableCalculatedColumnCells(document: SpreadsheetDocumentState, table: SpreadsheetTable, columnIndex?: number, syncFormulaPlan?: any): void;
  refreshTableCalculatedColumnFormulasFromBody(document: SpreadsheetDocumentState, table: SpreadsheetTable): void;
  getTableCalculatedColumnGroupKey(tableId: string, columnIndex: number): string;
  isTableCalculatedColumnFullyOverridden(table: SpreadsheetTable, columnIndex: number, overrides: SpreadsheetTableColumn["calculatedFormulaOverrides"]): boolean;
  syncTableCalculatedColumnsForCellEdits(document: SpreadsheetDocumentState, edits: readonly TableCalculatedColumnCellEdit[], syncFormulaPlan?: any): boolean;
  getResizedTableColumns(sheet: Worksheet, table: SpreadsheetTable, bounds: RectBounds): SpreadsheetTableColumn[];
  getResizedTableFilter(filter: SpreadsheetTableFilter | undefined, bounds: RectBounds): SpreadsheetTableFilter | undefined;
  resolveTableColumnIndex(table: SpreadsheetTable, columnIdOrIndex: string | number): number;
  rowSegmentHasContent(sheet: Worksheet, row: number, bounds: RectBounds): boolean;
  tableBoundsOverlapOtherTable(table: SpreadsheetTable, bounds: RectBounds): boolean;
  getTableTotalFormula(table: SpreadsheetTable, columnIndex: number, totalFunction: SpreadsheetTableTotalFunction): string | null;
  clearTableTotalRowCells(document: SpreadsheetDocumentState, table: SpreadsheetTable): void;
  ensureTableHeaderCells(document: SpreadsheetDocumentState, table: SpreadsheetTable, syncFormulaPlan?: any): void;
  applyTableTotalRowCells(document: SpreadsheetDocumentState, table: SpreadsheetTable, syncFormulaPlan?: any): void;
  isTableNameAvailable(name: string, excludeTableId?: string): boolean;
  resolveTable(tableIdOrName: string): SpreadsheetTable | undefined;
  resolveTableTarget(target: Extract<WorksheetFilterTarget, { kind: "table" }>): SpreadsheetTable | undefined;
  hasActiveTableFilters(sheetId: string): boolean;
  isTableAutoFilterAvailable(table: SpreadsheetTable): boolean;
  getTableAutoFilterTables(tables: Record<string, SpreadsheetTable>): Record<string, SpreadsheetTable>;
  cloneTable(table: SpreadsheetTable): SpreadsheetTable;
  getTableWorksheetFilter(table: SpreadsheetTable): WorksheetFilter;
  setTableFilterFromWorksheetFilter(table: SpreadsheetTable, filter: WorksheetFilter): void;
  toTableFilter(filter: WorksheetFilter): SpreadsheetTableFilter | undefined;
  cloneFilterSortOptional(sort: WorksheetFilterSort | undefined): WorksheetFilterSort | undefined;
  updateTableFilterSort(target: Extract<WorksheetFilterTarget, { kind: "table" }>, sort: WorksheetFilterSort): void;
  resolveSheetCoord(sheet: Worksheet | undefined, coord: CellCoord): CellCoord;
  createSheet(id: string, name: string): Worksheet;
  initState(initialDocument?: WorkbookDocument): Pick<
  SpreadsheetDocumentState,
  | "sheets"
  | "sheetOrder"
  | "namedRanges"
  | "tables"
  | "pivotSources"
  | "pivotTables"
  | "sheetObjects"
  > & {
  config?: { rows?: number; cols?: number };
  };
  persistState(): void;
  doRecalc(dirtyRoots?: Iterable<string>): void;
  resolveFormulaPivotData(request: FormulaPivotDataRequest): CellValue;
  getNumericBackend(): NumericBackend;
  getLocale(): string | undefined;
  getWorkbookName(): string | undefined;
  setWorkbookName(name: string | null | undefined): boolean;
  getFunctionLanguage(): FormulaLanguageSetting;
  getResolvedFunctionLanguage(): any;
  getDateOrderPreference(): DateOrderPreference;
  getSettings(): SpreadsheetSettings;
  getCustomColors(): string[];
  getFormulaFunctionRegistry(): FormulaFunctionRegistry;
  setFormulaFunctionPacks(packs: readonly FormulaFunctionPack[]): void;
  rememberCustomColor(color: string): void;
  setSettings(settings: Partial<SpreadsheetSettings>): void;
  setDateOrderPreference(dateOrderPreference: DateOrderPreference): void;
  rebuildFormulaPlan(document: Pick<SpreadsheetDocumentState, "sheets" | "sheetOrder" | "namedRanges" | "tables">): void;
  syncFormulaPlanCell(document: Pick<SpreadsheetDocumentState, "sheets" | "sheetOrder" | "namedRanges" | "tables">, sheetId: string, coord: string): void;
  createFormulaFunctionRegistry(packs: readonly FormulaFunctionPack[]): FormulaFunctionRegistry;
  refreshDocumentFormulaRegistry(document: SpreadsheetDocumentState): void;
  getOutlineAxisLimit(sheet: Worksheet, axis: WorksheetOutlineAxis): number;
  getOutlineRange(sheet: Worksheet, axis: WorksheetOutlineAxis, start: number, count: number): { start: number; end: number } | null;
  canGroupOutline(sheetId: string, axis: WorksheetOutlineAxis, start: number, count: number): boolean;
  groupOutline(sheetId: string, axis: WorksheetOutlineAxis, start: number, count: number): boolean;
  findOutlineGroupForRange(sheet: Worksheet, axis: WorksheetOutlineAxis, start: number, count: number): WorksheetOutlineGroup | null;
  canUngroupOutline(sheetId: string, axis: WorksheetOutlineAxis, start: number, count: number): boolean;
  ungroupOutline(sheetId: string, axis: WorksheetOutlineAxis, start: number, count: number): boolean;
  setAxisHidden(sheetId: string, axis: "row" | "column", start: number, count: number, hidden: boolean): boolean;
  normalizeFilteredRows(rows: Iterable<number> | Record<number, boolean>): Record<number, boolean>;
  hasSpillInRange(sheet: Worksheet, bounds: RectBounds): boolean;
  canSortRange(sheetId: string, sheet: Worksheet, bounds: RectBounds, sortCol: number): boolean;
  normalizeTableSortKeys(table: SpreadsheetTable, sortKeys: readonly SpreadsheetTableSortKey[]): SpreadsheetTableSortKey[];
  getSortableRowIndexes(bounds: RectBounds): number[];
  reorderRangeRows(sheetId: string, bounds: RectBounds, sourceRows: number[], orderedRows: number[]): void;
  cloneSortedCell(cell: CellData): CellData;
  prepareSortedCell(cell: CellData, sourceRow: number, destinationRow: number): CellData;
  createChartDataResolverOptions(sheetId: string, dataOptions: ChartDataOptions | undefined): ResolveRangeChartDataOptions | null;
  resolveRangeChartData(source: Extract<ChartDataSource, { kind: "range" }>, dataOptions: ChartDataOptions | undefined): ResolvedChartData | null;
  resolveTableChartData(source: Extract<ChartDataSource, { kind: "table" }>, dataOptions: ChartDataOptions | undefined): ResolvedChartData | null;
  resolveNamedRangeChartData(source: Extract<ChartDataSource, { kind: "namedRange" }>, dataOptions: ChartDataOptions | undefined, worksheetId?: string): ResolvedChartData | null;
  resolvePivotTableResultChartData(source: Extract<ChartDataSource, { kind: "pivotTableResult" }>, dataOptions: ChartDataOptions | undefined): ResolvedChartData | null;
  resolveChartSeriesRangeValues(
    reference: ChartRangeReference | undefined,
    dataOptions: ChartDataOptions | undefined,
    includedIndexes?: readonly number[],
  ): Pick<ResolvedChartSeries, "valueCells" | "values"> | null;
  applyChartConfiguration(
    data: ResolvedChartData,
    chart: ChartSheetObjectSpec,
    dataOptions?: ChartDataOptions,
    worksheetId?: string,
    durableDataOverride?: ResolvedChartData,
  ): ResolvedChartData;
  getPivotMemberDisplayOptions(): {
  dateOrderPreference: DateOrderPreference;
  decimalSeparator: string;
  locale: string | undefined;
  thousandsSeparator: string;
  };
  isValidPivotChartConfiguration(current: SheetObject, chart: ChartSheetObjectSpec): boolean;
  compareCellsForSort(left: CellValue, right: CellValue, order: "asc" | "desc", collator: Intl.Collator): number;
  getSortValueRank(value: CellValue): number;
  toSortableNumber(value: CellValue): number;
  toSortableText(value: CellValue): string;
  normalizeFilterCriteria(criteria: Record<number, WorksheetFilterCriterion>, bounds: RectBounds): Record<number, WorksheetFilterCriterion>;
  getPreservedFilterSort(filter: WorksheetFilter | undefined, bounds: RectBounds): WorksheetFilterSort | undefined;
  getFilterSortForBounds(filter: WorksheetFilter | undefined, bounds: RectBounds): WorksheetFilterSort | undefined;
  updateFilterSort(sheetId: string, bounds: RectBounds, sort: WorksheetFilterSort | undefined): void;
  cloneFilterSort(sort: WorksheetFilterSort): WorksheetFilterSort;
  normalizeFilterSort(sort: WorksheetFilterSort | undefined, bounds: RectBounds): WorksheetFilterSort | undefined;
  filterMatchesBounds(filter: WorksheetFilter | undefined, bounds: RectBounds): boolean;
  normalizeFilterCriterion(criterion: WorksheetFilterCriterion): WorksheetFilterCriterion | null;
  filtersEqual(left: Worksheet["filters"] | undefined, right: Worksheet["filters"] | undefined): boolean;
  filterCriteriaEqual(left: WorksheetFilterCriterion | undefined, right: WorksheetFilterCriterion | undefined): boolean;
  tableStyleOptionsEqual(left: SpreadsheetTableStyleOptions, right: SpreadsheetTableStyleOptions): boolean;
  filterSortsEqual(left: WorksheetFilterSort | undefined, right: WorksheetFilterSort | undefined): boolean;
  evaluateFilterRegionsForSheet(sheet: Worksheet, tables?: Record<string, SpreadsheetTable>): Record<number, boolean>;
  reapplyFiltersForDocument(document: Pick<SpreadsheetDocumentState, "sheets" | "tables">): boolean;
  axisMapsEqual(left: Record<number, boolean> | undefined, right: Record<number, boolean> | undefined): boolean;
  trueAxisKeys(map: Record<number, boolean> | undefined): string[];
  countVisibleAxisEntries(hiddenMap: Record<number, boolean>, start: number, end: number): number;
  normalizeConditionalFormatRule(input: ConditionalFormatRuleInput, fallbackPriority?: any, options?: ConditionalFormatNormalizationOptions): ConditionalFormatRule | null;
  isValidConditionalFormatPivotScope(sheetId: string, scope: ConditionalFormatPivotScope): boolean;
  normalizeConditionalFormatRules(rules: ConditionalFormatRule[] | undefined, options?: ConditionalFormatNormalizationOptions): ConditionalFormatRule[];
  normalizeSheetConditionalFormats(sheet: Worksheet, options?: ConditionalFormatNormalizationOptions): void;
  syncNextBorderWriteOrder(): void;
  nextConditionalFormatRuleId(): string;
  planConditionalFormatRuleIds(count: number): GeneratedIdReservation;
  commitConditionalFormatRuleIds(reservation: GeneratedIdReservation): void;
  syncConditionalFormatCounter(): void;
  nextDataValidationId(): string;
  syncDataValidationCounter(): void;
  syncTableCounter(): void;
  nextSheetObjectId(): string;
  syncSheetObjectCounter(): void;
  getNextSheetObjectZIndex(sheetId: string): number;
  getPivotSlicerFieldMembers(pivotTableId: string, fieldId: string): {
  fieldKind: PivotSourceFieldKind;
  fieldName: string;
  members: Array<{ count: number; key: string; value: CellValue }>;
  } | null;
  withPivotSlicerFilter(definition: PivotDefinition, object: Extract<SheetObject, { kind: "slicer" }>, selectedMemberKeys: readonly string[] | undefined, members: readonly { key: string; value: CellValue }[]): PivotDefinition;
  withConnectedPivotSlicerFilters(pivotTable: SpreadsheetPivotTable, definition: PivotDefinition): PivotDefinition;
}
