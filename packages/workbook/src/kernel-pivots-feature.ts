import { type ConditionalFormatPivotScope, type CreatePivotTableInput, type PivotComputationTaskHandle, type PivotDataQuery, type PivotDataQueryResult, type PivotDefinition, type PivotDrillThroughResult, type PivotGeneratedCellMatch, type PivotRefreshPolicy, type PivotSource, type PivotSourceDirtiness, type PivotSourceId, type PivotSourceUpdateResult, type PivotTableDestination, type PivotTableId, type PivotTableRefreshAllResult, type PivotTableRefreshAllTask, type PivotTableRefreshResult, type PivotTableRefreshTask, type PivotTableResultState, type PivotTableResultWindow, type PivotTableResultWindowQuery, type ResolvedPivotSource, type SpreadsheetPivotTable, resolvePivotSourceData } from "./workbook-kernel-shared";
import type { WorkbookKernelContext } from "./workbook-kernel-context";
export const pivotsMethods = {
  resolvePivotSource(this: WorkbookKernelContext, source: PivotSource): ResolvedPivotSource {
    return resolvePivotSourceData(source, {
      grid: this.state.config,
      hasSheet: (sheetId) => !!this.state.sheets[sheetId],
      getTable: (tableId) => this.state.tables[tableId],
      getCellData: (sheetId, row, col) => this.getCellData(sheetId, row, col),
      numericBackend: this.numericBackend,
    });
  },

  addPivotSource(this: WorkbookKernelContext, source: PivotSource, resolvedSource?: ResolvedPivotSource): PivotSource | null {
    return this.pivotOrchestrator.addSource(source, resolvedSource);
  },

  getPivotSource(this: WorkbookKernelContext, sourceId: PivotSourceId): PivotSource | undefined {
    return this.pivotOrchestrator.getSource(sourceId);
  },

  getPivotSources(this: WorkbookKernelContext): Record<PivotSourceId, PivotSource> {
    return this.pivotOrchestrator.getSources();
  },

  getCachedResolvedPivotSource(this: WorkbookKernelContext, sourceId: PivotSourceId): ResolvedPivotSource | undefined {
    return this.pivotOrchestrator.getCachedResolvedSource(sourceId);
  },

  updatePivotSource(this: WorkbookKernelContext, source: PivotSource): PivotSourceUpdateResult {
    return this.pivotOrchestrator.updateSource(source);
  },

  setPivotSourceRefreshPolicy(this: WorkbookKernelContext, sourceId: PivotSourceId, refreshPolicy: PivotRefreshPolicy): PivotSource | null {
    const updated = this.pivotOrchestrator.setSourceRefreshPolicy(
      sourceId,
      refreshPolicy,
    );
    if (updated && refreshPolicy === "onSourceChange") {
      const dirtiness: PivotSourceDirtiness = updated.kind === "range"
        ? {
            ranges: [{
              sheetId: updated.sheetId,
              range: updated.range,
            }],
          }
        : { tableIds: new Set([updated.tableId]) };
      this.pivotOrchestrator.scheduleAutomaticSourcesRefresh(
        dirtiness,
        this.pivotComputationExecutor,
      );
    }
    return updated;
  },

  removePivotSource(this: WorkbookKernelContext, sourceId: PivotSourceId): boolean {
    return this.pivotOrchestrator.removeSource(sourceId);
  },

  createPivotTable(this: WorkbookKernelContext, input: CreatePivotTableInput): PivotTableRefreshResult {
    return this.pivotOrchestrator.create(input);
  },

  getPivotTable(this: WorkbookKernelContext, pivotTableIdOrName: string): SpreadsheetPivotTable | undefined {
    return this.pivotOrchestrator.get(pivotTableIdOrName);
  },

  getPivotTables(this: WorkbookKernelContext): Record<PivotTableId, SpreadsheetPivotTable> {
    return this.pivotOrchestrator.getAll();
  },

  getPivotTableResultState(this: WorkbookKernelContext, pivotTableIdOrName: string): PivotTableResultState | undefined {
    return this.pivotOrchestrator.getResultState(pivotTableIdOrName);
  },

  isPivotTableComputing(this: WorkbookKernelContext, pivotTableIdOrName: string): boolean {
    const pivotTable = this.pivotOrchestrator.get(pivotTableIdOrName);
    return pivotTable
      ? (this.pivotComputationTasks.get(pivotTable.id)?.size ?? 0) > 0
      : false;
  },

  cancelPivotTableComputation(this: WorkbookKernelContext, pivotTableIdOrName: string): boolean {
    const pivotTable = this.pivotOrchestrator.get(pivotTableIdOrName);
    if (!pivotTable) return false;
    const tasks = this.pivotComputationTasks.get(pivotTable.id);
    if (!tasks || tasks.size === 0) return false;
    for (const task of [...tasks]) task.cancel();
    return true;
  },

  getPivotTableResultWindow(this: WorkbookKernelContext, pivotTableIdOrName: string, query?: PivotTableResultWindowQuery): PivotTableResultWindow | undefined {
    return this.pivotOrchestrator.getResultWindow(pivotTableIdOrName, query);
  },

  getPivotTableData(this: WorkbookKernelContext, pivotTableIdOrName: string, query: PivotDataQuery): PivotDataQueryResult {
    return this.pivotOrchestrator.getData(pivotTableIdOrName, query);
  },

  getPivotTableDataAtCell(this: WorkbookKernelContext, sheetId: string, row: number, col: number, query: PivotDataQuery): PivotDataQueryResult {
    return this.pivotOrchestrator.getDataAtCell(sheetId, row, col, query);
  },

  getPivotTableDetailsAtCell(this: WorkbookKernelContext, sheetId: string, row: number, col: number): PivotDrillThroughResult {
    return this.pivotOrchestrator.getDetailsAtCell(sheetId, row, col);
  },

  canShowPivotTableDetailsAtCell(this: WorkbookKernelContext, sheetId: string, row: number, col: number): boolean {
    return this.pivotOrchestrator.canShowDetailsAtCell(sheetId, row, col);
  },

  getPivotGeneratedCell(this: WorkbookKernelContext, sheetId: string, row: number, col: number): PivotGeneratedCellMatch | null {
    return this.pivotOrchestrator.findGeneratedCell(sheetId, row, col);
  },

  getConditionalFormatPivotScopeAtCell(this: WorkbookKernelContext, sheetId: string, row: number, col: number): ConditionalFormatPivotScope | null {
    return this.pivotOrchestrator.getConditionalFormatScopeAtCell(
      sheetId,
      row,
      col,
    );
  },

  refreshPivotTable(this: WorkbookKernelContext, pivotTableIdOrName: string): PivotTableRefreshResult {
    return this.pivotOrchestrator.refresh(pivotTableIdOrName);
  },

  refreshAllPivotTables(this: WorkbookKernelContext): PivotTableRefreshAllResult {
    return this.pivotOrchestrator.refreshAll();
  },

  refreshAllPivotTablesAsync(this: WorkbookKernelContext): PivotTableRefreshAllTask {
    return this.pivotOrchestrator.refreshAllAsync(
      this.pivotComputationExecutor,
    );
  },

  refreshPivotTableAsync(this: WorkbookKernelContext, pivotTableIdOrName: string): PivotTableRefreshTask {
    return this.pivotOrchestrator.refreshAsync(
      pivotTableIdOrName,
      this.pivotComputationExecutor,
    );
  },

  updatePivotTableDefinition(this: WorkbookKernelContext, pivotTableIdOrName: string, definition: PivotDefinition): PivotTableRefreshResult {
    const pivotTable = this.pivotOrchestrator.get(pivotTableIdOrName);
    if (!pivotTable) {
      return this.pivotOrchestrator.updateDefinition(
        pivotTableIdOrName,
        definition,
      );
    }
    return this.pivotOrchestrator.updateDefinition(
      pivotTable.id,
      this.withConnectedPivotSlicerFilters(pivotTable, definition),
    );
  },

  updatePivotTableDefinitionAsync(this: WorkbookKernelContext, pivotTableIdOrName: string, definition: PivotDefinition): PivotTableRefreshTask {
    const pivotTable = this.pivotOrchestrator.get(pivotTableIdOrName);
    return this.pivotOrchestrator.updateDefinitionAsync(
      pivotTable?.id ?? pivotTableIdOrName,
      pivotTable
        ? this.withConnectedPivotSlicerFilters(pivotTable, definition)
        : definition,
      this.pivotComputationExecutor,
    );
  },

  registerPivotComputationTask(this: WorkbookKernelContext, pivotTableIds: readonly PivotTableId[], task: PivotComputationTaskHandle): void {
    const ids = [...new Set(pivotTableIds)];
    if (ids.length === 0) return;
    for (const pivotTableId of ids) {
      const tasks = this.pivotComputationTasks.get(pivotTableId) ?? new Set();
      tasks.add(task);
      this.pivotComputationTasks.set(pivotTableId, tasks);
    }
    this.notify();

    const unregister = (): void => {
      let changed = false;
      for (const pivotTableId of ids) {
        const tasks = this.pivotComputationTasks.get(pivotTableId);
        if (!tasks?.delete(task)) continue;
        changed = true;
        if (tasks.size === 0) this.pivotComputationTasks.delete(pivotTableId);
      }
      if (changed) this.notify();
    };
    void task.result.then(unregister, unregister);
  },

  movePivotTable(this: WorkbookKernelContext, pivotTableIdOrName: string, destination: PivotTableDestination): PivotTableRefreshResult {
    return this.pivotOrchestrator.move(pivotTableIdOrName, destination);
  },

  duplicatePivotTable(this: WorkbookKernelContext, pivotTableIdOrName: string, destination: PivotTableDestination): PivotTableRefreshResult {
    return this.pivotOrchestrator.duplicate(pivotTableIdOrName, destination);
  },

  renamePivotTable(this: WorkbookKernelContext, pivotTableIdOrName: string, name: string): boolean {
    return this.pivotOrchestrator.rename(pivotTableIdOrName, name);
  },

  removePivotTable(this: WorkbookKernelContext, pivotTableIdOrName: string): boolean {
    return this.pivotOrchestrator.remove(pivotTableIdOrName);
  },
};
export type PivotsMethods = typeof pivotsMethods;