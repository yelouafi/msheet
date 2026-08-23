import type { WorkbookKernel } from "./WorkbookKernel";
import type { FormulaFunctionRegistryReadView } from "@msheet/formula/function-registry";
import type { WorkbookReadView } from "./readonly-runtime-view";

export type { WorkbookReadView } from "./readonly-runtime-view";

/** Public workbook operations exposed by the SpreadsheetEngine façade. */
export interface SpreadsheetEngineApi {
  subscribe(...args: Parameters<WorkbookKernel["subscribe"]>): ReturnType<WorkbookKernel["subscribe"]>;
  /**
   * Returns a lazy, runtime-enforced read-only view of the current document.
   * The view is not structured-cloneable; use `createDocumentSnapshot()` or
   * `createWorkbookDocument()` when an owned clone is required.
   */
  getState(...args: Parameters<WorkbookKernel["getState"]>): WorkbookReadView<ReturnType<WorkbookKernel["getState"]>>;
  getRuntimeRevision(...args: Parameters<WorkbookKernel["getRuntimeRevision"]>): ReturnType<WorkbookKernel["getRuntimeRevision"]>;
  getRuntimeIdentity(...args: Parameters<WorkbookKernel["getRuntimeIdentity"]>): ReturnType<WorkbookKernel["getRuntimeIdentity"]>;
  createDocumentSnapshot(...args: Parameters<WorkbookKernel["createDocumentSnapshot"]>): ReturnType<WorkbookKernel["createDocumentSnapshot"]>;
  createCellSnapshot(...args: Parameters<WorkbookKernel["createCellSnapshot"]>): ReturnType<WorkbookKernel["createCellSnapshot"]>;
  createCellRangeSnapshot(...args: Parameters<WorkbookKernel["createCellRangeSnapshot"]>): ReturnType<WorkbookKernel["createCellRangeSnapshot"]>;
  captureDocumentHistoryCheckpoint(...args: Parameters<WorkbookKernel["captureDocumentHistoryCheckpoint"]>): ReturnType<WorkbookKernel["captureDocumentHistoryCheckpoint"]>;
  captureCellHistoryCheckpoint(...args: Parameters<WorkbookKernel["captureCellHistoryCheckpoint"]>): ReturnType<WorkbookKernel["captureCellHistoryCheckpoint"]>;
  captureCellRangeHistoryCheckpoint(...args: Parameters<WorkbookKernel["captureCellRangeHistoryCheckpoint"]>): ReturnType<WorkbookKernel["captureCellRangeHistoryCheckpoint"]>;
  restoreHistoryCheckpoint(...args: Parameters<WorkbookKernel["restoreHistoryCheckpoint"]>): ReturnType<WorkbookKernel["restoreHistoryCheckpoint"]>;
  canUseCellSnapshotHistory(...args: Parameters<WorkbookKernel["canUseCellSnapshotHistory"]>): ReturnType<WorkbookKernel["canUseCellSnapshotHistory"]>;
  canUseCellRangeSnapshotHistory(...args: Parameters<WorkbookKernel["canUseCellRangeSnapshotHistory"]>): ReturnType<WorkbookKernel["canUseCellRangeSnapshotHistory"]>;
  createWorkbookDocument(...args: Parameters<WorkbookKernel["createWorkbookDocument"]>): ReturnType<WorkbookKernel["createWorkbookDocument"]>;
  createPersistedState(...args: Parameters<WorkbookKernel["createPersistedState"]>): ReturnType<WorkbookKernel["createPersistedState"]>;
  ensureGridSize(...args: Parameters<WorkbookKernel["ensureGridSize"]>): ReturnType<WorkbookKernel["ensureGridSize"]>;
  getSheetGridSize(...args: Parameters<WorkbookKernel["getSheetGridSize"]>): ReturnType<WorkbookKernel["getSheetGridSize"]>;
  ensureSheetGridSize(...args: Parameters<WorkbookKernel["ensureSheetGridSize"]>): ReturnType<WorkbookKernel["ensureSheetGridSize"]>;
  getDataValidationRules(...args: Parameters<WorkbookKernel["getDataValidationRules"]>): ReturnType<WorkbookKernel["getDataValidationRules"]>;
  getDataValidationRule(...args: Parameters<WorkbookKernel["getDataValidationRule"]>): ReturnType<WorkbookKernel["getDataValidationRule"]>;
  getDataValidationResult(...args: Parameters<WorkbookKernel["getDataValidationResult"]>): ReturnType<WorkbookKernel["getDataValidationResult"]>;
  resolveDataValidationSource(...args: Parameters<WorkbookKernel["resolveDataValidationSource"]>): ReturnType<WorkbookKernel["resolveDataValidationSource"]>;
  addListDataValidationRule(...args: Parameters<WorkbookKernel["addListDataValidationRule"]>): ReturnType<WorkbookKernel["addListDataValidationRule"]>;
  addBooleanDataValidationRule(...args: Parameters<WorkbookKernel["addBooleanDataValidationRule"]>): ReturnType<WorkbookKernel["addBooleanDataValidationRule"]>;
  addNumericDataValidationRule(...args: Parameters<WorkbookKernel["addNumericDataValidationRule"]>): ReturnType<WorkbookKernel["addNumericDataValidationRule"]>;
  addCustomFormulaDataValidationRule(...args: Parameters<WorkbookKernel["addCustomFormulaDataValidationRule"]>): ReturnType<WorkbookKernel["addCustomFormulaDataValidationRule"]>;
  parseDataValidationNumericOperand(...args: Parameters<WorkbookKernel["parseDataValidationNumericOperand"]>): ReturnType<WorkbookKernel["parseDataValidationNumericOperand"]>;
  clearDataValidationRules(...args: Parameters<WorkbookKernel["clearDataValidationRules"]>): ReturnType<WorkbookKernel["clearDataValidationRules"]>;
  replaceDataValidationRules(...args: Parameters<WorkbookKernel["replaceDataValidationRules"]>): ReturnType<WorkbookKernel["replaceDataValidationRules"]>;
  replaceDataValidationRangeBundle(...args: Parameters<WorkbookKernel["replaceDataValidationRangeBundle"]>): ReturnType<WorkbookKernel["replaceDataValidationRangeBundle"]>;
  rewriteDataValidationFormulaReferencesForMove(...args: Parameters<WorkbookKernel["rewriteDataValidationFormulaReferencesForMove"]>): ReturnType<WorkbookKernel["rewriteDataValidationFormulaReferencesForMove"]>;
  rewriteConditionalFormatFormulaReferencesForMove(...args: Parameters<WorkbookKernel["rewriteConditionalFormatFormulaReferencesForMove"]>): ReturnType<WorkbookKernel["rewriteConditionalFormatFormulaReferencesForMove"]>;
  setCellInput(...args: Parameters<WorkbookKernel["setCellInput"]>): ReturnType<WorkbookKernel["setCellInput"]>;
  setCellHyperlink(...args: Parameters<WorkbookKernel["setCellHyperlink"]>): ReturnType<WorkbookKernel["setCellHyperlink"]>;
  removeCellHyperlink(...args: Parameters<WorkbookKernel["removeCellHyperlink"]>): ReturnType<WorkbookKernel["removeCellHyperlink"]>;
  fillRange(...args: Parameters<WorkbookKernel["fillRange"]>): ReturnType<WorkbookKernel["fillRange"]>;
  writeRangeFill(...args: Parameters<WorkbookKernel["writeRangeFill"]>): ReturnType<WorkbookKernel["writeRangeFill"]>;
  moveRangeBundle(...args: Parameters<WorkbookKernel["moveRangeBundle"]>): ReturnType<WorkbookKernel["moveRangeBundle"]>;
  placeRangeBundle(...args: Parameters<WorkbookKernel["placeRangeBundle"]>): ReturnType<WorkbookKernel["placeRangeBundle"]>;
  deleteRangeCells(...args: Parameters<WorkbookKernel["deleteRangeCells"]>): ReturnType<WorkbookKernel["deleteRangeCells"]>;
  writeCells(...args: Parameters<WorkbookKernel["writeCells"]>): ReturnType<WorkbookKernel["writeCells"]>;
  createPreparedCellInputBatchTask(...args: Parameters<WorkbookKernel["createPreparedCellInputBatchTask"]>): ReturnType<WorkbookKernel["createPreparedCellInputBatchTask"]>;
  writePreparedCellInputBatch(...args: Parameters<WorkbookKernel["writePreparedCellInputBatch"]>): ReturnType<WorkbookKernel["writePreparedCellInputBatch"]>;
  clearCells(...args: Parameters<WorkbookKernel["clearCells"]>): ReturnType<WorkbookKernel["clearCells"]>;
  preflightRangeBundleClear(...args: Parameters<WorkbookKernel["preflightRangeBundleClear"]>): ReturnType<WorkbookKernel["preflightRangeBundleClear"]>;
  clearRangeBundle(...args: Parameters<WorkbookKernel["clearRangeBundle"]>): ReturnType<WorkbookKernel["clearRangeBundle"]>;
  clearRangeFormattingBundle(...args: Parameters<WorkbookKernel["clearRangeFormattingBundle"]>): ReturnType<WorkbookKernel["clearRangeFormattingBundle"]>;
  formatCells(...args: Parameters<WorkbookKernel["formatCells"]>): ReturnType<WorkbookKernel["formatCells"]>;
  formatCellPatches(...args: Parameters<WorkbookKernel["formatCellPatches"]>): ReturnType<WorkbookKernel["formatCellPatches"]>;
  addConditionalFormatRule(...args: Parameters<WorkbookKernel["addConditionalFormatRule"]>): ReturnType<WorkbookKernel["addConditionalFormatRule"]>;
  updateConditionalFormatRule(...args: Parameters<WorkbookKernel["updateConditionalFormatRule"]>): ReturnType<WorkbookKernel["updateConditionalFormatRule"]>;
  deleteConditionalFormatRule(...args: Parameters<WorkbookKernel["deleteConditionalFormatRule"]>): ReturnType<WorkbookKernel["deleteConditionalFormatRule"]>;
  clearConditionalFormatRules(...args: Parameters<WorkbookKernel["clearConditionalFormatRules"]>): ReturnType<WorkbookKernel["clearConditionalFormatRules"]>;
  clearConditionalFormatRulesInRanges(...args: Parameters<WorkbookKernel["clearConditionalFormatRulesInRanges"]>): ReturnType<WorkbookKernel["clearConditionalFormatRulesInRanges"]>;
  moveConditionalFormatRule(...args: Parameters<WorkbookKernel["moveConditionalFormatRule"]>): ReturnType<WorkbookKernel["moveConditionalFormatRule"]>;
  duplicateConditionalFormatRule(...args: Parameters<WorkbookKernel["duplicateConditionalFormatRule"]>): ReturnType<WorkbookKernel["duplicateConditionalFormatRule"]>;
  patchBorderEdges(...args: Parameters<WorkbookKernel["patchBorderEdges"]>): ReturnType<WorkbookKernel["patchBorderEdges"]>;
  getSheetObject(...args: Parameters<WorkbookKernel["getSheetObject"]>): ReturnType<WorkbookKernel["getSheetObject"]>;
  getSheetObjects(...args: Parameters<WorkbookKernel["getSheetObjects"]>): ReturnType<WorkbookKernel["getSheetObjects"]>;
  createPivotSlicerSheetObject(...args: Parameters<WorkbookKernel["createPivotSlicerSheetObject"]>): ReturnType<WorkbookKernel["createPivotSlicerSheetObject"]>;
  createPivotTimelineSheetObject(...args: Parameters<WorkbookKernel["createPivotTimelineSheetObject"]>): ReturnType<WorkbookKernel["createPivotTimelineSheetObject"]>;
  setPivotTimelineLevel(...args: Parameters<WorkbookKernel["setPivotTimelineLevel"]>): ReturnType<WorkbookKernel["setPivotTimelineLevel"]>;
  setPivotSlicerSelection(...args: Parameters<WorkbookKernel["setPivotSlicerSelection"]>): ReturnType<WorkbookKernel["setPivotSlicerSelection"]>;
  setPivotSlicerSelectionAsync(...args: Parameters<WorkbookKernel["setPivotSlicerSelectionAsync"]>): ReturnType<WorkbookKernel["setPivotSlicerSelectionAsync"]>;
  setPivotSlicerConnections(...args: Parameters<WorkbookKernel["setPivotSlicerConnections"]>): ReturnType<WorkbookKernel["setPivotSlicerConnections"]>;
  setPivotSlicerConnectionsAsync(...args: Parameters<WorkbookKernel["setPivotSlicerConnectionsAsync"]>): ReturnType<WorkbookKernel["setPivotSlicerConnectionsAsync"]>;
  createChartSheetObject(...args: Parameters<WorkbookKernel["createChartSheetObject"]>): ReturnType<WorkbookKernel["createChartSheetObject"]>;
  createPivotChartSheetObject(...args: Parameters<WorkbookKernel["createPivotChartSheetObject"]>): ReturnType<WorkbookKernel["createPivotChartSheetObject"]>;
  updateChartSpec(...args: Parameters<WorkbookKernel["updateChartSpec"]>): ReturnType<WorkbookKernel["updateChartSpec"]>;
  updateChartSource(...args: Parameters<WorkbookKernel["updateChartSource"]>): ReturnType<WorkbookKernel["updateChartSource"]>;
  getResolvedBubbleChartDefinition(...args: Parameters<WorkbookKernel["getResolvedBubbleChartDefinition"]>): ReturnType<WorkbookKernel["getResolvedBubbleChartDefinition"]>;
  getResolvedChartData(...args: Parameters<WorkbookKernel["getResolvedChartData"]>): ReturnType<WorkbookKernel["getResolvedChartData"]>;
  updateSheetObjectAnchor(...args: Parameters<WorkbookKernel["updateSheetObjectAnchor"]>): ReturnType<WorkbookKernel["updateSheetObjectAnchor"]>;
  updateSheetObjectZIndex(...args: Parameters<WorkbookKernel["updateSheetObjectZIndex"]>): ReturnType<WorkbookKernel["updateSheetObjectZIndex"]>;
  duplicateSheetObject(...args: Parameters<WorkbookKernel["duplicateSheetObject"]>): ReturnType<WorkbookKernel["duplicateSheetObject"]>;
  removeSheetObject(...args: Parameters<WorkbookKernel["removeSheetObject"]>): ReturnType<WorkbookKernel["removeSheetObject"]>;
  addSheet(...args: Parameters<WorkbookKernel["addSheet"]>): ReturnType<WorkbookKernel["addSheet"]>;
  duplicateSheet(...args: Parameters<WorkbookKernel["duplicateSheet"]>): ReturnType<WorkbookKernel["duplicateSheet"]>;
  moveSheet(...args: Parameters<WorkbookKernel["moveSheet"]>): ReturnType<WorkbookKernel["moveSheet"]>;
  getSheetVisibility(...args: Parameters<WorkbookKernel["getSheetVisibility"]>): ReturnType<WorkbookKernel["getSheetVisibility"]>;
  setSheetVisibility(...args: Parameters<WorkbookKernel["setSheetVisibility"]>): ReturnType<WorkbookKernel["setSheetVisibility"]>;
  getSheetGridlinesVisibility(...args: Parameters<WorkbookKernel["getSheetGridlinesVisibility"]>): ReturnType<WorkbookKernel["getSheetGridlinesVisibility"]>;
  setSheetGridlinesVisibility(...args: Parameters<WorkbookKernel["setSheetGridlinesVisibility"]>): ReturnType<WorkbookKernel["setSheetGridlinesVisibility"]>;
  getSheetTabColor(...args: Parameters<WorkbookKernel["getSheetTabColor"]>): ReturnType<WorkbookKernel["getSheetTabColor"]>;
  setSheetTabColor(...args: Parameters<WorkbookKernel["setSheetTabColor"]>): ReturnType<WorkbookKernel["setSheetTabColor"]>;
  removeSheet(...args: Parameters<WorkbookKernel["removeSheet"]>): ReturnType<WorkbookKernel["removeSheet"]>;
  renameSheet(...args: Parameters<WorkbookKernel["renameSheet"]>): ReturnType<WorkbookKernel["renameSheet"]>;
  defineNamedRange(...args: Parameters<WorkbookKernel["defineNamedRange"]>): ReturnType<WorkbookKernel["defineNamedRange"]>;
  defineNamedFormula(...args: Parameters<WorkbookKernel["defineNamedFormula"]>): ReturnType<WorkbookKernel["defineNamedFormula"]>;
  removeNamedRange(...args: Parameters<WorkbookKernel["removeNamedRange"]>): ReturnType<WorkbookKernel["removeNamedRange"]>;
  renameNamedRange(...args: Parameters<WorkbookKernel["renameNamedRange"]>): ReturnType<WorkbookKernel["renameNamedRange"]>;
  createTable(...args: Parameters<WorkbookKernel["createTable"]>): ReturnType<WorkbookKernel["createTable"]>;
  createTableFromRange(...args: Parameters<WorkbookKernel["createTableFromRange"]>): ReturnType<WorkbookKernel["createTableFromRange"]>;
  resizeTable(...args: Parameters<WorkbookKernel["resizeTable"]>): ReturnType<WorkbookKernel["resizeTable"]>;
  setTableTotalRow(...args: Parameters<WorkbookKernel["setTableTotalRow"]>): ReturnType<WorkbookKernel["setTableTotalRow"]>;
  setTableColumnTotal(...args: Parameters<WorkbookKernel["setTableColumnTotal"]>): ReturnType<WorkbookKernel["setTableColumnTotal"]>;
  setTableStyleOptions(...args: Parameters<WorkbookKernel["setTableStyleOptions"]>): ReturnType<WorkbookKernel["setTableStyleOptions"]>;
  renameTable(...args: Parameters<WorkbookKernel["renameTable"]>): ReturnType<WorkbookKernel["renameTable"]>;
  removeTable(...args: Parameters<WorkbookKernel["removeTable"]>): ReturnType<WorkbookKernel["removeTable"]>;
  insertTableRows(...args: Parameters<WorkbookKernel["insertTableRows"]>): ReturnType<WorkbookKernel["insertTableRows"]>;
  deleteTableRows(...args: Parameters<WorkbookKernel["deleteTableRows"]>): ReturnType<WorkbookKernel["deleteTableRows"]>;
  canTrimWhitespaceInRanges(...args: Parameters<WorkbookKernel["canTrimWhitespaceInRanges"]>): ReturnType<WorkbookKernel["canTrimWhitespaceInRanges"]>;
  trimWhitespaceInRanges(...args: Parameters<WorkbookKernel["trimWhitespaceInRanges"]>): ReturnType<WorkbookKernel["trimWhitespaceInRanges"]>;
  canRemoveDuplicatesFromRange(...args: Parameters<WorkbookKernel["canRemoveDuplicatesFromRange"]>): ReturnType<WorkbookKernel["canRemoveDuplicatesFromRange"]>;
  removeDuplicatesFromRange(...args: Parameters<WorkbookKernel["removeDuplicatesFromRange"]>): ReturnType<WorkbookKernel["removeDuplicatesFromRange"]>;
  removeTableDuplicates(...args: Parameters<WorkbookKernel["removeTableDuplicates"]>): ReturnType<WorkbookKernel["removeTableDuplicates"]>;
  sortTableByColumns(...args: Parameters<WorkbookKernel["sortTableByColumns"]>): ReturnType<WorkbookKernel["sortTableByColumns"]>;
  insertTableColumns(...args: Parameters<WorkbookKernel["insertTableColumns"]>): ReturnType<WorkbookKernel["insertTableColumns"]>;
  deleteTableColumns(...args: Parameters<WorkbookKernel["deleteTableColumns"]>): ReturnType<WorkbookKernel["deleteTableColumns"]>;
  getTable(...args: Parameters<WorkbookKernel["getTable"]>): ReturnType<WorkbookKernel["getTable"]>;
  getTables(...args: Parameters<WorkbookKernel["getTables"]>): ReturnType<WorkbookKernel["getTables"]>;
  resolvePivotSource(...args: Parameters<WorkbookKernel["resolvePivotSource"]>): ReturnType<WorkbookKernel["resolvePivotSource"]>;
  addPivotSource(...args: Parameters<WorkbookKernel["addPivotSource"]>): ReturnType<WorkbookKernel["addPivotSource"]>;
  getPivotSource(...args: Parameters<WorkbookKernel["getPivotSource"]>): ReturnType<WorkbookKernel["getPivotSource"]>;
  getPivotSources(...args: Parameters<WorkbookKernel["getPivotSources"]>): ReturnType<WorkbookKernel["getPivotSources"]>;
  /** Read-only view of the runtime Pivot source cache. */
  getCachedResolvedPivotSource(...args: Parameters<WorkbookKernel["getCachedResolvedPivotSource"]>): WorkbookReadView<ReturnType<WorkbookKernel["getCachedResolvedPivotSource"]>>;
  updatePivotSource(...args: Parameters<WorkbookKernel["updatePivotSource"]>): ReturnType<WorkbookKernel["updatePivotSource"]>;
  setPivotSourceRefreshPolicy(...args: Parameters<WorkbookKernel["setPivotSourceRefreshPolicy"]>): ReturnType<WorkbookKernel["setPivotSourceRefreshPolicy"]>;
  removePivotSource(...args: Parameters<WorkbookKernel["removePivotSource"]>): ReturnType<WorkbookKernel["removePivotSource"]>;
  createPivotTable(...args: Parameters<WorkbookKernel["createPivotTable"]>): ReturnType<WorkbookKernel["createPivotTable"]>;
  getPivotTable(...args: Parameters<WorkbookKernel["getPivotTable"]>): ReturnType<WorkbookKernel["getPivotTable"]>;
  getPivotTables(...args: Parameters<WorkbookKernel["getPivotTables"]>): ReturnType<WorkbookKernel["getPivotTables"]>;
  getPivotTableResultState(...args: Parameters<WorkbookKernel["getPivotTableResultState"]>): ReturnType<WorkbookKernel["getPivotTableResultState"]>;
  isPivotTableComputing(...args: Parameters<WorkbookKernel["isPivotTableComputing"]>): ReturnType<WorkbookKernel["isPivotTableComputing"]>;
  cancelPivotTableComputation(...args: Parameters<WorkbookKernel["cancelPivotTableComputation"]>): ReturnType<WorkbookKernel["cancelPivotTableComputation"]>;
  getPivotTableResultWindow(...args: Parameters<WorkbookKernel["getPivotTableResultWindow"]>): ReturnType<WorkbookKernel["getPivotTableResultWindow"]>;
  getPivotTableData(...args: Parameters<WorkbookKernel["getPivotTableData"]>): ReturnType<WorkbookKernel["getPivotTableData"]>;
  getPivotTableDataAtCell(...args: Parameters<WorkbookKernel["getPivotTableDataAtCell"]>): ReturnType<WorkbookKernel["getPivotTableDataAtCell"]>;
  getPivotTableDetailsAtCell(...args: Parameters<WorkbookKernel["getPivotTableDetailsAtCell"]>): ReturnType<WorkbookKernel["getPivotTableDetailsAtCell"]>;
  canShowPivotTableDetailsAtCell(...args: Parameters<WorkbookKernel["canShowPivotTableDetailsAtCell"]>): ReturnType<WorkbookKernel["canShowPivotTableDetailsAtCell"]>;
  getPivotGeneratedCell(...args: Parameters<WorkbookKernel["getPivotGeneratedCell"]>): ReturnType<WorkbookKernel["getPivotGeneratedCell"]>;
  getConditionalFormatPivotScopeAtCell(...args: Parameters<WorkbookKernel["getConditionalFormatPivotScopeAtCell"]>): ReturnType<WorkbookKernel["getConditionalFormatPivotScopeAtCell"]>;
  refreshPivotTable(...args: Parameters<WorkbookKernel["refreshPivotTable"]>): ReturnType<WorkbookKernel["refreshPivotTable"]>;
  refreshAllPivotTables(...args: Parameters<WorkbookKernel["refreshAllPivotTables"]>): ReturnType<WorkbookKernel["refreshAllPivotTables"]>;
  refreshAllPivotTablesAsync(...args: Parameters<WorkbookKernel["refreshAllPivotTablesAsync"]>): ReturnType<WorkbookKernel["refreshAllPivotTablesAsync"]>;
  refreshPivotTableAsync(...args: Parameters<WorkbookKernel["refreshPivotTableAsync"]>): ReturnType<WorkbookKernel["refreshPivotTableAsync"]>;
  updatePivotTableDefinition(...args: Parameters<WorkbookKernel["updatePivotTableDefinition"]>): ReturnType<WorkbookKernel["updatePivotTableDefinition"]>;
  updatePivotTableDefinitionAsync(...args: Parameters<WorkbookKernel["updatePivotTableDefinitionAsync"]>): ReturnType<WorkbookKernel["updatePivotTableDefinitionAsync"]>;
  movePivotTable(...args: Parameters<WorkbookKernel["movePivotTable"]>): ReturnType<WorkbookKernel["movePivotTable"]>;
  duplicatePivotTable(...args: Parameters<WorkbookKernel["duplicatePivotTable"]>): ReturnType<WorkbookKernel["duplicatePivotTable"]>;
  renamePivotTable(...args: Parameters<WorkbookKernel["renamePivotTable"]>): ReturnType<WorkbookKernel["renamePivotTable"]>;
  removePivotTable(...args: Parameters<WorkbookKernel["removePivotTable"]>): ReturnType<WorkbookKernel["removePivotTable"]>;
  canMergeRange(...args: Parameters<WorkbookKernel["canMergeRange"]>): ReturnType<WorkbookKernel["canMergeRange"]>;
  mergeRange(...args: Parameters<WorkbookKernel["mergeRange"]>): ReturnType<WorkbookKernel["mergeRange"]>;
  hasMergeInRange(...args: Parameters<WorkbookKernel["hasMergeInRange"]>): ReturnType<WorkbookKernel["hasMergeInRange"]>;
  splitRange(...args: Parameters<WorkbookKernel["splitRange"]>): ReturnType<WorkbookKernel["splitRange"]>;
  setColumnWidth(...args: Parameters<WorkbookKernel["setColumnWidth"]>): ReturnType<WorkbookKernel["setColumnWidth"]>;
  setColumnWidths(...args: Parameters<WorkbookKernel["setColumnWidths"]>): ReturnType<WorkbookKernel["setColumnWidths"]>;
  setRowHeight(...args: Parameters<WorkbookKernel["setRowHeight"]>): ReturnType<WorkbookKernel["setRowHeight"]>;
  setFreezePanes(...args: Parameters<WorkbookKernel["setFreezePanes"]>): ReturnType<WorkbookKernel["setFreezePanes"]>;
  getOutlineGroups(...args: Parameters<WorkbookKernel["getOutlineGroups"]>): ReturnType<WorkbookKernel["getOutlineGroups"]>;
  canGroupRows(...args: Parameters<WorkbookKernel["canGroupRows"]>): ReturnType<WorkbookKernel["canGroupRows"]>;
  canGroupColumns(...args: Parameters<WorkbookKernel["canGroupColumns"]>): ReturnType<WorkbookKernel["canGroupColumns"]>;
  groupRows(...args: Parameters<WorkbookKernel["groupRows"]>): ReturnType<WorkbookKernel["groupRows"]>;
  groupColumns(...args: Parameters<WorkbookKernel["groupColumns"]>): ReturnType<WorkbookKernel["groupColumns"]>;
  canUngroupRows(...args: Parameters<WorkbookKernel["canUngroupRows"]>): ReturnType<WorkbookKernel["canUngroupRows"]>;
  canUngroupColumns(...args: Parameters<WorkbookKernel["canUngroupColumns"]>): ReturnType<WorkbookKernel["canUngroupColumns"]>;
  ungroupRows(...args: Parameters<WorkbookKernel["ungroupRows"]>): ReturnType<WorkbookKernel["ungroupRows"]>;
  ungroupColumns(...args: Parameters<WorkbookKernel["ungroupColumns"]>): ReturnType<WorkbookKernel["ungroupColumns"]>;
  setOutlineGroupCollapsed(...args: Parameters<WorkbookKernel["setOutlineGroupCollapsed"]>): ReturnType<WorkbookKernel["setOutlineGroupCollapsed"]>;
  setOutlineLevel(...args: Parameters<WorkbookKernel["setOutlineLevel"]>): ReturnType<WorkbookKernel["setOutlineLevel"]>;
  hideRows(...args: Parameters<WorkbookKernel["hideRows"]>): ReturnType<WorkbookKernel["hideRows"]>;
  showRows(...args: Parameters<WorkbookKernel["showRows"]>): ReturnType<WorkbookKernel["showRows"]>;
  hideColumns(...args: Parameters<WorkbookKernel["hideColumns"]>): ReturnType<WorkbookKernel["hideColumns"]>;
  showColumns(...args: Parameters<WorkbookKernel["showColumns"]>): ReturnType<WorkbookKernel["showColumns"]>;
  isRowHidden(...args: Parameters<WorkbookKernel["isRowHidden"]>): ReturnType<WorkbookKernel["isRowHidden"]>;
  isRowManuallyHidden(...args: Parameters<WorkbookKernel["isRowManuallyHidden"]>): ReturnType<WorkbookKernel["isRowManuallyHidden"]>;
  isRowFiltered(...args: Parameters<WorkbookKernel["isRowFiltered"]>): ReturnType<WorkbookKernel["isRowFiltered"]>;
  getEffectiveHiddenRows(...args: Parameters<WorkbookKernel["getEffectiveHiddenRows"]>): ReturnType<WorkbookKernel["getEffectiveHiddenRows"]>;
  getEffectiveHiddenColumns(...args: Parameters<WorkbookKernel["getEffectiveHiddenColumns"]>): ReturnType<WorkbookKernel["getEffectiveHiddenColumns"]>;
  setFilteredRows(...args: Parameters<WorkbookKernel["setFilteredRows"]>): ReturnType<WorkbookKernel["setFilteredRows"]>;
  clearFilteredRows(...args: Parameters<WorkbookKernel["clearFilteredRows"]>): ReturnType<WorkbookKernel["clearFilteredRows"]>;
  applyRangeFilter(...args: Parameters<WorkbookKernel["applyRangeFilter"]>): ReturnType<WorkbookKernel["applyRangeFilter"]>;
  applyFilterTarget(...args: Parameters<WorkbookKernel["applyFilterTarget"]>): ReturnType<WorkbookKernel["applyFilterTarget"]>;
  clearRangeFilters(...args: Parameters<WorkbookKernel["clearRangeFilters"]>): ReturnType<WorkbookKernel["clearRangeFilters"]>;
  clearFilterTarget(...args: Parameters<WorkbookKernel["clearFilterTarget"]>): ReturnType<WorkbookKernel["clearFilterTarget"]>;
  setFilterColumnCriterion(...args: Parameters<WorkbookKernel["setFilterColumnCriterion"]>): ReturnType<WorkbookKernel["setFilterColumnCriterion"]>;
  setFilterTargetColumnCriterion(...args: Parameters<WorkbookKernel["setFilterTargetColumnCriterion"]>): ReturnType<WorkbookKernel["setFilterTargetColumnCriterion"]>;
  clearFilterColumnCriterion(...args: Parameters<WorkbookKernel["clearFilterColumnCriterion"]>): ReturnType<WorkbookKernel["clearFilterColumnCriterion"]>;
  clearFilterTargetColumnCriterion(...args: Parameters<WorkbookKernel["clearFilterTargetColumnCriterion"]>): ReturnType<WorkbookKernel["clearFilterTargetColumnCriterion"]>;
  sortFilterByColumn(...args: Parameters<WorkbookKernel["sortFilterByColumn"]>): ReturnType<WorkbookKernel["sortFilterByColumn"]>;
  sortFilterTargetByColumn(...args: Parameters<WorkbookKernel["sortFilterTargetByColumn"]>): ReturnType<WorkbookKernel["sortFilterTargetByColumn"]>;
  sortFilterByColor(...args: Parameters<WorkbookKernel["sortFilterByColor"]>): ReturnType<WorkbookKernel["sortFilterByColor"]>;
  sortFilterTargetByColor(...args: Parameters<WorkbookKernel["sortFilterTargetByColor"]>): ReturnType<WorkbookKernel["sortFilterTargetByColor"]>;
  sortRangeByColumn(...args: Parameters<WorkbookKernel["sortRangeByColumn"]>): ReturnType<WorkbookKernel["sortRangeByColumn"]>;
  sortRangeByColor(...args: Parameters<WorkbookKernel["sortRangeByColor"]>): ReturnType<WorkbookKernel["sortRangeByColor"]>;
  reapplyRangeFilters(...args: Parameters<WorkbookKernel["reapplyRangeFilters"]>): ReturnType<WorkbookKernel["reapplyRangeFilters"]>;
  reapplyFilterTarget(...args: Parameters<WorkbookKernel["reapplyFilterTarget"]>): ReturnType<WorkbookKernel["reapplyFilterTarget"]>;
  isColumnHidden(...args: Parameters<WorkbookKernel["isColumnHidden"]>): ReturnType<WorkbookKernel["isColumnHidden"]>;
  canInsertRows(...args: Parameters<WorkbookKernel["canInsertRows"]>): ReturnType<WorkbookKernel["canInsertRows"]>;
  insertRows(...args: Parameters<WorkbookKernel["insertRows"]>): ReturnType<WorkbookKernel["insertRows"]>;
  canDeleteRows(...args: Parameters<WorkbookKernel["canDeleteRows"]>): ReturnType<WorkbookKernel["canDeleteRows"]>;
  deleteRows(...args: Parameters<WorkbookKernel["deleteRows"]>): ReturnType<WorkbookKernel["deleteRows"]>;
  canInsertColumns(...args: Parameters<WorkbookKernel["canInsertColumns"]>): ReturnType<WorkbookKernel["canInsertColumns"]>;
  insertColumns(...args: Parameters<WorkbookKernel["insertColumns"]>): ReturnType<WorkbookKernel["insertColumns"]>;
  canDeleteColumns(...args: Parameters<WorkbookKernel["canDeleteColumns"]>): ReturnType<WorkbookKernel["canDeleteColumns"]>;
  deleteColumns(...args: Parameters<WorkbookKernel["deleteColumns"]>): ReturnType<WorkbookKernel["deleteColumns"]>;
  canInsertCells(...args: Parameters<WorkbookKernel["canInsertCells"]>): ReturnType<WorkbookKernel["canInsertCells"]>;
  insertCells(...args: Parameters<WorkbookKernel["insertCells"]>): ReturnType<WorkbookKernel["insertCells"]>;
  canDeleteCells(...args: Parameters<WorkbookKernel["canDeleteCells"]>): ReturnType<WorkbookKernel["canDeleteCells"]>;
  deleteCells(...args: Parameters<WorkbookKernel["deleteCells"]>): ReturnType<WorkbookKernel["deleteCells"]>;
  /** Read-only worksheet view. Use `createDocumentSnapshot()` to clone. */
  getSheet(...args: Parameters<WorkbookKernel["getSheet"]>): WorkbookReadView<ReturnType<WorkbookKernel["getSheet"]>>;
  getWorksheetPrintSettings(...args: Parameters<WorkbookKernel["getWorksheetPrintSettings"]>): ReturnType<WorkbookKernel["getWorksheetPrintSettings"]>;
  setWorksheetPrintSettings(...args: Parameters<WorkbookKernel["setWorksheetPrintSettings"]>): ReturnType<WorkbookKernel["setWorksheetPrintSettings"]>;
  getWorksheetProtection(...args: Parameters<WorkbookKernel["getWorksheetProtection"]>): ReturnType<WorkbookKernel["getWorksheetProtection"]>;
  setWorksheetProtection(...args: Parameters<WorkbookKernel["setWorksheetProtection"]>): ReturnType<WorkbookKernel["setWorksheetProtection"]>;
  getCellProtection(...args: Parameters<WorkbookKernel["getCellProtection"]>): ReturnType<WorkbookKernel["getCellProtection"]>;
  setCellProtection(...args: Parameters<WorkbookKernel["setCellProtection"]>): ReturnType<WorkbookKernel["setCellProtection"]>;
  getResolvedCoord(...args: Parameters<WorkbookKernel["getResolvedCoord"]>): ReturnType<WorkbookKernel["getResolvedCoord"]>;
  getMergeInfo(...args: Parameters<WorkbookKernel["getMergeInfo"]>): WorkbookReadView<ReturnType<WorkbookKernel["getMergeInfo"]>>;
  getExpandedBounds(...args: Parameters<WorkbookKernel["getExpandedBounds"]>): ReturnType<WorkbookKernel["getExpandedBounds"]>;
  getCurrentRegion(...args: Parameters<WorkbookKernel["getCurrentRegion"]>): ReturnType<WorkbookKernel["getCurrentRegion"]>;
  getCurrentRegionWithinCellLimit(...args: Parameters<WorkbookKernel["getCurrentRegionWithinCellLimit"]>): ReturnType<WorkbookKernel["getCurrentRegionWithinCellLimit"]>;
  getUsedRange(...args: Parameters<WorkbookKernel["getUsedRange"]>): ReturnType<WorkbookKernel["getUsedRange"]>;
  getLastUsedCell(...args: Parameters<WorkbookKernel["getLastUsedCell"]>): ReturnType<WorkbookKernel["getLastUsedCell"]>;
  findCellsByKind(...args: Parameters<WorkbookKernel["findCellsByKind"]>): ReturnType<WorkbookKernel["findCellsByKind"]>;
  findVisibleCells(...args: Parameters<WorkbookKernel["findVisibleCells"]>): ReturnType<WorkbookKernel["findVisibleCells"]>;
  /** Read-only cell view. Use `createCellSnapshot()` to clone. */
  getCellData(...args: Parameters<WorkbookKernel["getCellData"]>): WorkbookReadView<ReturnType<WorkbookKernel["getCellData"]>>;
  getNamedRange(...args: Parameters<WorkbookKernel["getNamedRange"]>): ReturnType<WorkbookKernel["getNamedRange"]>;
  getNamedRangeByStorageKey(...args: Parameters<WorkbookKernel["getNamedRangeByStorageKey"]>): ReturnType<WorkbookKernel["getNamedRangeByStorageKey"]>;
  getNamedRanges(...args: Parameters<WorkbookKernel["getNamedRanges"]>): ReturnType<WorkbookKernel["getNamedRanges"]>;
  evaluateDefinedNameValue(...args: Parameters<WorkbookKernel["evaluateDefinedNameValue"]>): WorkbookReadView<ReturnType<WorkbookKernel["evaluateDefinedNameValue"]>>;
  resolveGoToTarget(...args: Parameters<WorkbookKernel["resolveGoToTarget"]>): ReturnType<WorkbookKernel["resolveGoToTarget"]>;
  findCells(...args: Parameters<WorkbookKernel["findCells"]>): ReturnType<WorkbookKernel["findCells"]>;
  findNextCell(...args: Parameters<WorkbookKernel["findNextCell"]>): ReturnType<WorkbookKernel["findNextCell"]>;
  getNumericBackend(...args: Parameters<WorkbookKernel["getNumericBackend"]>): ReturnType<WorkbookKernel["getNumericBackend"]>;
  getLocale(...args: Parameters<WorkbookKernel["getLocale"]>): ReturnType<WorkbookKernel["getLocale"]>;
  getWorkbookName(...args: Parameters<WorkbookKernel["getWorkbookName"]>): ReturnType<WorkbookKernel["getWorkbookName"]>;
  setWorkbookName(...args: Parameters<WorkbookKernel["setWorkbookName"]>): ReturnType<WorkbookKernel["setWorkbookName"]>;
  getFunctionLanguage(...args: Parameters<WorkbookKernel["getFunctionLanguage"]>): ReturnType<WorkbookKernel["getFunctionLanguage"]>;
  getResolvedFunctionLanguage(...args: Parameters<WorkbookKernel["getResolvedFunctionLanguage"]>): ReturnType<WorkbookKernel["getResolvedFunctionLanguage"]>;
  getDateOrderPreference(...args: Parameters<WorkbookKernel["getDateOrderPreference"]>): ReturnType<WorkbookKernel["getDateOrderPreference"]>;
  getSettings(...args: Parameters<WorkbookKernel["getSettings"]>): ReturnType<WorkbookKernel["getSettings"]>;
  getCustomColors(...args: Parameters<WorkbookKernel["getCustomColors"]>): ReturnType<WorkbookKernel["getCustomColors"]>;
  getFormulaFunctionRegistry(...args: Parameters<WorkbookKernel["getFormulaFunctionRegistry"]>): FormulaFunctionRegistryReadView;
  setFormulaFunctionPacks(...args: Parameters<WorkbookKernel["setFormulaFunctionPacks"]>): ReturnType<WorkbookKernel["setFormulaFunctionPacks"]>;
  rememberCustomColor(...args: Parameters<WorkbookKernel["rememberCustomColor"]>): ReturnType<WorkbookKernel["rememberCustomColor"]>;
  setSettings(...args: Parameters<WorkbookKernel["setSettings"]>): ReturnType<WorkbookKernel["setSettings"]>;
  setDateOrderPreference(...args: Parameters<WorkbookKernel["setDateOrderPreference"]>): ReturnType<WorkbookKernel["setDateOrderPreference"]>;
}

export type SpreadsheetEngineObjectReadOwnership =
  | "runtime-membrane"
  | "intrinsic-readonly"
  | "frozen-token"
  | "host-callback"
  | "host-service"
  | "owned-result";

export type SpreadsheetEngineObjectReturnMethodName = {
  [MethodName in keyof SpreadsheetEngineApi]:
    SpreadsheetEngineApi[MethodName] extends (...args: any[]) => infer Result
      ? [Extract<Exclude<Awaited<Result>, null | undefined>, object>] extends [never]
        ? never
        : MethodName
      : never;
}[keyof SpreadsheetEngineApi];

/**
 * Exhaustive ownership classification for every public object/function
 * return, including commands, snapshots, live reads, callbacks, and host
 * tasks. The `Record` constraint fails the Workbook build when another such
 * method is added without an ownership decision. The façade consumes the same
 * classification, so the audit cannot drift from runtime wrapping.
 */
export const SPREADSHEET_ENGINE_OBJECT_RETURN_OWNERSHIP = {
  subscribe: "host-callback",
  getState: "runtime-membrane",
  createDocumentSnapshot: "owned-result",
  createCellSnapshot: "owned-result",
  createCellRangeSnapshot: "owned-result",
  captureDocumentHistoryCheckpoint: "frozen-token",
  captureCellHistoryCheckpoint: "frozen-token",
  captureCellRangeHistoryCheckpoint: "frozen-token",
  createWorkbookDocument: "owned-result",
  createPersistedState: "owned-result",
  getSheetGridSize: "owned-result",
  getDataValidationRules: "owned-result",
  getDataValidationRule: "owned-result",
  getDataValidationResult: "owned-result",
  resolveDataValidationSource: "owned-result",
  parseDataValidationNumericOperand: "owned-result",
  setCellInput: "owned-result",
  fillRange: "owned-result",
  writeRangeFill: "owned-result",
  moveRangeBundle: "owned-result",
  placeRangeBundle: "owned-result",
  deleteRangeCells: "owned-result",
  writeCells: "owned-result",
  createPreparedCellInputBatchTask: "host-service",
  writePreparedCellInputBatch: "owned-result",
  clearCells: "owned-result",
  preflightRangeBundleClear: "owned-result",
  clearRangeBundle: "owned-result",
  clearRangeFormattingBundle: "owned-result",
  formatCells: "owned-result",
  formatCellPatches: "owned-result",
  patchBorderEdges: "owned-result",
  getSheetObject: "owned-result",
  getSheetObjects: "owned-result",
  createPivotSlicerSheetObject: "owned-result",
  createPivotTimelineSheetObject: "owned-result",
  setPivotTimelineLevel: "owned-result",
  setPivotSlicerSelection: "owned-result",
  setPivotSlicerSelectionAsync: "host-service",
  setPivotSlicerConnections: "owned-result",
  setPivotSlicerConnectionsAsync: "host-service",
  createChartSheetObject: "owned-result",
  createPivotChartSheetObject: "owned-result",
  updateChartSpec: "owned-result",
  updateChartSource: "owned-result",
  getResolvedBubbleChartDefinition: "owned-result",
  getResolvedChartData: "owned-result",
  updateSheetObjectAnchor: "owned-result",
  updateSheetObjectZIndex: "owned-result",
  duplicateSheetObject: "owned-result",
  createTable: "owned-result",
  createTableFromRange: "owned-result",
  resizeTable: "owned-result",
  setTableTotalRow: "owned-result",
  setTableColumnTotal: "owned-result",
  setTableStyleOptions: "owned-result",
  insertTableRows: "owned-result",
  deleteTableRows: "owned-result",
  trimWhitespaceInRanges: "owned-result",
  removeDuplicatesFromRange: "owned-result",
  removeTableDuplicates: "owned-result",
  sortTableByColumns: "owned-result",
  insertTableColumns: "owned-result",
  deleteTableColumns: "owned-result",
  getTable: "owned-result",
  getTables: "owned-result",
  resolvePivotSource: "owned-result",
  addPivotSource: "owned-result",
  getPivotSource: "owned-result",
  getPivotSources: "owned-result",
  updatePivotSource: "owned-result",
  setPivotSourceRefreshPolicy: "owned-result",
  createPivotTable: "owned-result",
  getPivotTable: "owned-result",
  getPivotTables: "owned-result",
  getPivotTableResultState: "owned-result",
  getPivotTableResultWindow: "owned-result",
  getPivotTableData: "owned-result",
  getPivotTableDataAtCell: "owned-result",
  getPivotTableDetailsAtCell: "owned-result",
  getPivotGeneratedCell: "owned-result",
  getConditionalFormatPivotScopeAtCell: "owned-result",
  refreshPivotTable: "owned-result",
  refreshAllPivotTables: "owned-result",
  refreshAllPivotTablesAsync: "host-service",
  refreshPivotTableAsync: "host-service",
  updatePivotTableDefinition: "owned-result",
  updatePivotTableDefinitionAsync: "host-service",
  movePivotTable: "owned-result",
  duplicatePivotTable: "owned-result",
  canMergeRange: "owned-result",
  mergeRange: "owned-result",
  getOutlineGroups: "owned-result",
  getEffectiveHiddenRows: "owned-result",
  getEffectiveHiddenColumns: "owned-result",
  getSheet: "runtime-membrane",
  getWorksheetPrintSettings: "owned-result",
  getWorksheetProtection: "owned-result",
  getCellProtection: "owned-result",
  setCellProtection: "owned-result",
  getResolvedCoord: "owned-result",
  getCellData: "runtime-membrane",
  getMergeInfo: "runtime-membrane",
  getExpandedBounds: "owned-result",
  getCurrentRegion: "owned-result",
  getCurrentRegionWithinCellLimit: "owned-result",
  getUsedRange: "owned-result",
  getLastUsedCell: "owned-result",
  findCellsByKind: "owned-result",
  findVisibleCells: "owned-result",
  getNamedRange: "owned-result",
  getNamedRangeByStorageKey: "owned-result",
  getNamedRanges: "owned-result",
  evaluateDefinedNameValue: "runtime-membrane",
  resolveGoToTarget: "owned-result",
  findCells: "owned-result",
  findNextCell: "owned-result",
  getSettings: "owned-result",
  getCustomColors: "owned-result",
  getCachedResolvedPivotSource: "runtime-membrane",
  getFormulaFunctionRegistry: "intrinsic-readonly",
  getRuntimeIdentity: "frozen-token",
  getNumericBackend: "intrinsic-readonly",
} as const satisfies Record<
  SpreadsheetEngineObjectReturnMethodName,
  SpreadsheetEngineObjectReadOwnership
>;

/** @deprecated Use SPREADSHEET_ENGINE_OBJECT_RETURN_OWNERSHIP. */
export const SPREADSHEET_ENGINE_OBJECT_READ_OWNERSHIP =
  SPREADSHEET_ENGINE_OBJECT_RETURN_OWNERSHIP;

/** Runtime method names bound by the SpreadsheetEngine façade. */
export const SPREADSHEET_ENGINE_METHOD_NAMES = [
  "subscribe",
  "getState",
  "getRuntimeRevision",
  "getRuntimeIdentity",
  "createDocumentSnapshot",
  "createCellSnapshot",
  "createCellRangeSnapshot",
  "captureDocumentHistoryCheckpoint",
  "captureCellHistoryCheckpoint",
  "captureCellRangeHistoryCheckpoint",
  "restoreHistoryCheckpoint",
  "canUseCellSnapshotHistory",
  "canUseCellRangeSnapshotHistory",
  "createWorkbookDocument",
  "createPersistedState",
  "ensureGridSize",
  "getSheetGridSize",
  "ensureSheetGridSize",
  "getDataValidationRules",
  "getDataValidationRule",
  "getDataValidationResult",
  "resolveDataValidationSource",
  "addListDataValidationRule",
  "addBooleanDataValidationRule",
  "addNumericDataValidationRule",
  "addCustomFormulaDataValidationRule",
  "parseDataValidationNumericOperand",
  "clearDataValidationRules",
  "replaceDataValidationRules",
  "replaceDataValidationRangeBundle",
  "rewriteDataValidationFormulaReferencesForMove",
  "rewriteConditionalFormatFormulaReferencesForMove",
  "setCellInput",
  "setCellHyperlink",
  "removeCellHyperlink",
  "fillRange",
  "writeRangeFill",
  "moveRangeBundle",
  "placeRangeBundle",
  "deleteRangeCells",
  "writeCells",
  "createPreparedCellInputBatchTask",
  "writePreparedCellInputBatch",
  "clearCells",
  "preflightRangeBundleClear",
  "clearRangeBundle",
  "clearRangeFormattingBundle",
  "formatCells",
  "formatCellPatches",
  "addConditionalFormatRule",
  "updateConditionalFormatRule",
  "deleteConditionalFormatRule",
  "clearConditionalFormatRules",
  "clearConditionalFormatRulesInRanges",
  "moveConditionalFormatRule",
  "duplicateConditionalFormatRule",
  "patchBorderEdges",
  "getSheetObject",
  "getSheetObjects",
  "createPivotSlicerSheetObject",
  "createPivotTimelineSheetObject",
  "setPivotTimelineLevel",
  "setPivotSlicerSelection",
  "setPivotSlicerSelectionAsync",
  "setPivotSlicerConnections",
  "setPivotSlicerConnectionsAsync",
  "createChartSheetObject",
  "createPivotChartSheetObject",
  "updateChartSpec",
  "updateChartSource",
  "getResolvedBubbleChartDefinition",
  "getResolvedChartData",
  "updateSheetObjectAnchor",
  "updateSheetObjectZIndex",
  "duplicateSheetObject",
  "removeSheetObject",
  "addSheet",
  "duplicateSheet",
  "moveSheet",
  "getSheetVisibility",
  "setSheetVisibility",
  "getSheetGridlinesVisibility",
  "setSheetGridlinesVisibility",
  "getSheetTabColor",
  "setSheetTabColor",
  "removeSheet",
  "renameSheet",
  "defineNamedRange",
  "defineNamedFormula",
  "removeNamedRange",
  "renameNamedRange",
  "createTable",
  "createTableFromRange",
  "resizeTable",
  "setTableTotalRow",
  "setTableColumnTotal",
  "setTableStyleOptions",
  "renameTable",
  "removeTable",
  "insertTableRows",
  "deleteTableRows",
  "canTrimWhitespaceInRanges",
  "trimWhitespaceInRanges",
  "canRemoveDuplicatesFromRange",
  "removeDuplicatesFromRange",
  "removeTableDuplicates",
  "sortTableByColumns",
  "insertTableColumns",
  "deleteTableColumns",
  "getTable",
  "getTables",
  "resolvePivotSource",
  "addPivotSource",
  "getPivotSource",
  "getPivotSources",
  "getCachedResolvedPivotSource",
  "updatePivotSource",
  "setPivotSourceRefreshPolicy",
  "removePivotSource",
  "createPivotTable",
  "getPivotTable",
  "getPivotTables",
  "getPivotTableResultState",
  "isPivotTableComputing",
  "cancelPivotTableComputation",
  "getPivotTableResultWindow",
  "getPivotTableData",
  "getPivotTableDataAtCell",
  "getPivotTableDetailsAtCell",
  "canShowPivotTableDetailsAtCell",
  "getPivotGeneratedCell",
  "getConditionalFormatPivotScopeAtCell",
  "refreshPivotTable",
  "refreshAllPivotTables",
  "refreshAllPivotTablesAsync",
  "refreshPivotTableAsync",
  "updatePivotTableDefinition",
  "updatePivotTableDefinitionAsync",
  "movePivotTable",
  "duplicatePivotTable",
  "renamePivotTable",
  "removePivotTable",
  "canMergeRange",
  "mergeRange",
  "hasMergeInRange",
  "splitRange",
  "setColumnWidth",
  "setColumnWidths",
  "setRowHeight",
  "setFreezePanes",
  "getOutlineGroups",
  "canGroupRows",
  "canGroupColumns",
  "groupRows",
  "groupColumns",
  "canUngroupRows",
  "canUngroupColumns",
  "ungroupRows",
  "ungroupColumns",
  "setOutlineGroupCollapsed",
  "setOutlineLevel",
  "hideRows",
  "showRows",
  "hideColumns",
  "showColumns",
  "isRowHidden",
  "isRowManuallyHidden",
  "isRowFiltered",
  "getEffectiveHiddenRows",
  "getEffectiveHiddenColumns",
  "setFilteredRows",
  "clearFilteredRows",
  "applyRangeFilter",
  "applyFilterTarget",
  "clearRangeFilters",
  "clearFilterTarget",
  "setFilterColumnCriterion",
  "setFilterTargetColumnCriterion",
  "clearFilterColumnCriterion",
  "clearFilterTargetColumnCriterion",
  "sortFilterByColumn",
  "sortFilterTargetByColumn",
  "sortFilterByColor",
  "sortFilterTargetByColor",
  "sortRangeByColumn",
  "sortRangeByColor",
  "reapplyRangeFilters",
  "reapplyFilterTarget",
  "isColumnHidden",
  "canInsertRows",
  "insertRows",
  "canDeleteRows",
  "deleteRows",
  "canInsertColumns",
  "insertColumns",
  "canDeleteColumns",
  "deleteColumns",
  "canInsertCells",
  "insertCells",
  "canDeleteCells",
  "deleteCells",
  "getSheet",
  "getWorksheetPrintSettings",
  "setWorksheetPrintSettings",
  "getWorksheetProtection",
  "setWorksheetProtection",
  "getCellProtection",
  "setCellProtection",
  "getResolvedCoord",
  "getMergeInfo",
  "getExpandedBounds",
  "getCurrentRegion",
  "getCurrentRegionWithinCellLimit",
  "getUsedRange",
  "getLastUsedCell",
  "findCellsByKind",
  "findVisibleCells",
  "getCellData",
  "getNamedRange",
  "getNamedRangeByStorageKey",
  "getNamedRanges",
  "evaluateDefinedNameValue",
  "resolveGoToTarget",
  "findCells",
  "findNextCell",
  "getNumericBackend",
  "getLocale",
  "getWorkbookName",
  "setWorkbookName",
  "getFunctionLanguage",
  "getResolvedFunctionLanguage",
  "getDateOrderPreference",
  "getSettings",
  "getCustomColors",
  "getFormulaFunctionRegistry",
  "setFormulaFunctionPacks",
  "rememberCustomColor",
  "setSettings",
  "setDateOrderPreference",
] as const satisfies readonly (keyof SpreadsheetEngineApi)[];

type SpreadsheetEngineMethodNameParity =
  Exclude<keyof SpreadsheetEngineApi, typeof SPREADSHEET_ENGINE_METHOD_NAMES[number]> extends never
    ? Exclude<typeof SPREADSHEET_ENGINE_METHOD_NAMES[number], keyof SpreadsheetEngineApi> extends never
      ? true
      : false
    : false;

const SPREADSHEET_ENGINE_METHOD_NAME_PARITY: SpreadsheetEngineMethodNameParity = true;
void SPREADSHEET_ENGINE_METHOD_NAME_PARITY;
