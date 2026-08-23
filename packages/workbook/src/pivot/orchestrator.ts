import type { RectBounds } from "@msheet/core/bounds";
import type { NumericBackend } from "@msheet/core/numeric";
import type {
  CellRange,
  ConditionalFormatPivotScope,
} from "@msheet/core/types";
import type { SpreadsheetDocumentState } from "../document-state";
import {
  getGeneratedIdOrdinal,
  planGeneratedIds,
  type GeneratedIdReservation,
} from "../generated-id";
import {
  clonePivotBlockingRegion,
  clonePivotDefinition,
  clonePivotSource,
  clonePivotSources,
  clonePivotTableResultState,
  createPivotTableResultWindow,
  cloneSpreadsheetPivotTable,
  cloneSpreadsheetPivotTables,
  createPivotGeneratedRegion,
  resolvePivotDataQuery,
  PivotComputationCanceledError,
  PivotSourceResolutionError,
  type CreatePivotTableInput,
  type PivotDataQuery,
  type PivotDataQueryResult,
  type PivotDrillThroughResult,
  type PivotDefinition,
  type PivotComputationExecutor,
  type PivotComputationOutput,
  type PivotGeneratedRegion,
  type PivotRefreshError,
  type PivotRefreshPolicy,
  type PivotSource,
  type PivotSourceId,
  type PivotSourceUpdateResult,
  type PivotTableDestination,
  type PivotTableId,
  type PivotTableRefreshResult,
  type PivotTableRefreshAllResult,
  type PivotTableRefreshAllTask,
  type PivotTableRefreshTask,
  type PivotTableResultState,
  type PivotTableSourceSnapshot,
  type PivotTableResultWindow,
  type PivotTableResultWindowQuery,
  type ResolvedPivotSource,
  type SpreadsheetPivotTable,
} from "./index";
import {
  completePivotArtifactComputation,
  computePivotArtifacts,
  preparePivotArtifactComputation,
  type ComputedPivotArtifacts,
  type PreparedPivotArtifactComputation,
} from "./artifact-builder";
import {
  createPivotSourceCacheState,
  isPivotSourceCacheCurrent,
  type PivotSourceCacheState,
} from "./cache";
import {
  countPivotConditionalFormatRules,
  createPivotConditionalFormatRanges,
  createPivotConditionalFormatScope,
  duplicatePivotConditionalFormatRules,
  setConditionalFormatRules,
} from "./conditional-format-scope";
import {
  preflightPivotDependencyCycle,
  type PivotDependencyPreflightOptions,
} from "./dependency-cycle";
import {
  isPivotPlacementError,
  preflightPivotPlacement,
  type PivotPlacementPreflightOptions,
} from "./placement";
import { preparePivotTableDuplicate } from "./duplicate";
import {
  canShowPivotDetailsAtCell,
  getPivotDetailsAtCell,
} from "./drill-through-lifecycle";
import {
  getAutomaticPivotRefreshSourceIds,
  getDirtyAutomaticPivotRefreshSourceIds,
  getRefreshOrderedPivotTables,
  preparePivotRefreshSourcePlan,
  type PivotSourceDirtiness,
} from "./refresh-planner";
import {
  createPivotExecutionRefreshError,
  createPivotRefreshError,
  recordPivotRefreshErrors,
} from "./refresh-errors";
import {
  clonePivotTableSourceSnapshot,
  createPivotTableSourceSnapshot,
  haveSamePivotSourceDependencies,
  haveSameResolvedPivotSourceDependencies,
} from "./source-snapshot";
import { synchronizePivotTableResultConsumers } from "./result-consumer-synchronizer";
import {
  findPivotGeneratedCell,
  hasPivotGeneratedRegionIntersection,
  type PivotGeneratedCellMatch,
} from "./result-region-query";

export type { PivotSourceDirtiness } from "./refresh-planner";
export type { PivotGeneratedCellMatch } from "./result-region-query";

export type PivotTableDefinitionBatchResult =
  | {
      ok: true;
      pivotTables: readonly SpreadsheetPivotTable[];
    }
  | {
      ok: false;
      error: PivotRefreshError;
    };

export interface PivotTableDefinitionBatchTask {
  cancel(): void;
  result: Promise<PivotTableDefinitionBatchResult>;
}

interface PivotDocumentMutationOptions {
  recalc?: boolean;
  reapplyFilters?: boolean;
  refreshAutomaticPivotSources?: boolean;
}

export interface PivotTableOrchestratorHost {
  getDocument(): SpreadsheetDocumentState;
  getDocumentRevision(): number;
  updateDocument(
    mutation: (document: SpreadsheetDocumentState) => void,
    options?: PivotDocumentMutationOptions,
  ): void;
  resolveSource(source: PivotSource): ResolvedPivotSource;
  getFormulaGraph(): ReadonlyMap<string, ReadonlySet<string>>;
  getLocale(): string | undefined;
  planConditionalFormatRuleIds(count: number): GeneratedIdReservation;
  commitConditionalFormatRuleIds(reservation: GeneratedIdReservation): void;
  notifyRuntimeChange(): void;
  registerComputationTask(
    pivotTableIds: readonly PivotTableId[],
    task: { cancel(): void; result: Promise<unknown> },
  ): void;
  rebuildFormulaPlan(document: SpreadsheetDocumentState): void;
  numericBackend: NumericBackend;
}

interface PreparedPivotRefreshComputation {
  pivotTable: SpreadsheetPivotTable;
  prepared: PreparedPivotArtifactComputation;
  resolvedSource: ResolvedPivotSource;
}

interface PreparedPivotRefreshBatch {
  documentRevision: number;
  locale: string | undefined;
  nextSources: Map<PivotSourceId, PivotSource>;
  sourceCaches: Map<PivotSourceId, PivotSourceCacheState>;
  pivotTables: SpreadsheetPivotTable[];
  computations: PreparedPivotRefreshComputation[];
  resolvedSources: Map<PivotSourceId, ResolvedPivotSource>;
}

interface PreparedPivotDefinitionUpdate {
  artifacts: ComputedPivotArtifacts;
  definition: PivotDefinition;
  pivotTable: SpreadsheetPivotTable;
  sourceCache: PivotSourceCacheState;
}

interface PreparedAsyncPivotDefinitionUpdate {
  definition: PivotDefinition;
  pivotTable: SpreadsheetPivotTable;
  prepared: PreparedPivotArtifactComputation;
  source: PivotSource;
  sourceCache: PivotSourceCacheState;
}

class PivotRefreshExecutionRejection {
  constructor(
    readonly cause: unknown,
    readonly computation: PreparedPivotRefreshComputation,
  ) {}
}

class PivotDefinitionBatchExecutionRejection {
  constructor(
    readonly cause: unknown,
    readonly candidate: PreparedAsyncPivotDefinitionUpdate,
  ) {}
}

interface ScheduledAutomaticPivotRefresh {
  executor: PivotComputationExecutor;
  sourceIds: ReadonlySet<PivotSourceId>;
  task: PivotTableRefreshAllTask;
}

export interface PivotRuntimeSnapshot {
  counter: number;
  resultStates: Map<PivotTableId, PivotTableResultState>;
  sourceCaches: Map<PivotSourceId, PivotSourceCacheState>;
  sourceSnapshots: Map<PivotTableId, PivotTableSourceSnapshot>;
}

export interface PivotTableIdReservation {
  ids: PivotTableId[];
  nextCounter: number;
}

export class PivotTableOrchestrator {
  private counter = 0;
  private resultStates = new Map<PivotTableId, PivotTableResultState>();
  private sourceCaches = new Map<PivotSourceId, PivotSourceCacheState>();
  /** Published per-report lineage retained for Show Details. */
  private sourceSnapshots = new Map<PivotTableId, PivotTableSourceSnapshot>();
  private automaticRefresh: ScheduledAutomaticPivotRefresh | null = null;

  constructor(private readonly host: PivotTableOrchestratorHost) {}

  syncCounter(): void {
    let maxId = 0;
    for (const pivotTable of Object.values(this.document.pivotTables)) {
      const ordinal = getGeneratedIdOrdinal(pivotTable.id, "pivot-table-");
      if (ordinal !== null) maxId = Math.max(maxId, ordinal);
    }
    this.counter = Math.max(this.counter, maxId);
  }

  /** Plans ids for a larger atomic workbook mutation without consuming them. */
  planPivotTableIds(count: number): PivotTableIdReservation {
    const reservation = planGeneratedIds(
      this.getSynchronizedCounter(),
      count,
      "pivot-table-",
      "PivotTable",
    );
    return {
      ids: reservation.ids,
      nextCounter: reservation.nextCounter,
    };
  }

  /** Publishes a previously planned reservation with its owning document mutation. */
  commitPivotTableIds(reservation: PivotTableIdReservation): void {
    this.counter = Math.max(this.counter, reservation.nextCounter);
  }

  resolveSource(source: PivotSource): ResolvedPivotSource {
    return this.host.resolveSource(source);
  }

  addSource(
    source: PivotSource,
    resolvedSource?: ResolvedPivotSource,
  ): PivotSource | null {
    if (this.document.pivotSources[source.id]) return null;

    const nextSource = clonePivotSource(source);
    const preparedCache = resolvedSource
      ? createPivotSourceCacheState(resolvedSource)
      : null;
    const sourceCache = preparedCache
      && isPivotSourceCacheCurrent(preparedCache, nextSource)
      ? preparedCache
      : createPivotSourceCacheState(this.resolveSource(nextSource));
    this.host.updateDocument((document) => {
      document.pivotSources[nextSource.id] = clonePivotSource(nextSource);
    }, { recalc: false, reapplyFilters: false });
    this.sourceCaches.set(nextSource.id, sourceCache);

    return clonePivotSource(nextSource);
  }

  getSource(sourceId: PivotSourceId): PivotSource | undefined {
    const source = this.document.pivotSources[sourceId];
    return source ? clonePivotSource(source) : undefined;
  }

  getSources(): Record<PivotSourceId, PivotSource> {
    return clonePivotSources(this.document.pivotSources);
  }

  getCachedResolvedSource(
    sourceId: PivotSourceId,
  ): ResolvedPivotSource | undefined {
    const source = this.document.pivotSources[sourceId];
    const cache = this.sourceCaches.get(sourceId);
    return source && cache && isPivotSourceCacheCurrent(cache, source)
      ? cache.resolvedSource
      : undefined;
  }

  /**
   * Rebinds runtime Pivot lineage after a range source and its unchanged data
   * move together. Returns the changed source when Pivot field/record
   * semantics differ, so the caller can reject or perform a real refresh.
   */
  synchronizeRangeMoveSourceRuntime(
    semanticSourceIds: ReadonlySet<PivotSourceId>,
    movedRangeSourceIds: ReadonlySet<PivotSourceId>,
  ): { ok: true } | { ok: false; sourceId: PivotSourceId } {
    const plans: Array<{
      sourceId: PivotSourceId;
      cache: PivotSourceCacheState;
      dependentPivotTableIds: PivotTableId[];
    }> = [];
    for (const sourceId of semanticSourceIds) {
      const source = this.document.pivotSources[sourceId];
      if (!source) continue;
      let cache: PivotSourceCacheState;
      try {
        cache = createPivotSourceCacheState(this.resolveSource(source));
      } catch {
        return { ok: false, sourceId };
      }
      const dependentPivotTableIds = Object.values(this.document.pivotTables)
        .filter((pivotTable) => pivotTable.sourceId === sourceId)
        .map((pivotTable) => pivotTable.id);
      const previous = this.sourceCaches.get(sourceId);
      if (
        dependentPivotTableIds.length > 0
        && (
          !previous
          || JSON.stringify({
            fields: previous.sourceSnapshot.fields.map(({ sourceColumn: _sourceColumn, ...field }) => field),
            records: previous.sourceSnapshot.records,
          }) !== JSON.stringify({
            fields: cache.sourceSnapshot.fields.map(({ sourceColumn: _sourceColumn, ...field }) => field),
            records: cache.sourceSnapshot.records,
          })
        )
      ) {
        return { ok: false, sourceId };
      }
      if (movedRangeSourceIds.has(sourceId)) {
        plans.push({ sourceId, cache, dependentPivotTableIds });
      }
    }

    for (const { sourceId, cache, dependentPivotTableIds } of plans) {
      const source = this.document.pivotSources[sourceId]!;
      this.sourceCaches.set(sourceId, cache);
      for (const pivotTableId of dependentPivotTableIds) {
        this.sourceSnapshots.set(
          pivotTableId,
          clonePivotTableSourceSnapshot(cache.sourceSnapshot),
        );
        const resultState = this.resultStates.get(pivotTableId);
        if (resultState) {
          this.resultStates.set(pivotTableId, {
            ...resultState,
            sourceRevision: source.revision,
          });
        }
      }
    }
    return { ok: true };
  }

  setSourceRefreshPolicy(
    sourceId: PivotSourceId,
    refreshPolicy: PivotRefreshPolicy,
  ): PivotSource | null {
    const source = this.document.pivotSources[sourceId];
    if (!source) return null;
    if (source.refreshPolicy === refreshPolicy) return clonePivotSource(source);

    const nextSource = {
      ...clonePivotSource(source),
      refreshPolicy,
    };
    this.host.updateDocument((document) => {
      document.pivotSources[sourceId] = clonePivotSource(nextSource);
    }, {
      recalc: false,
      reapplyFilters: false,
      refreshAutomaticPivotSources: false,
    });
    return clonePivotSource(nextSource);
  }

  updateSource(source: PivotSource): PivotSourceUpdateResult {
    const previousSource = this.document.pivotSources[source.id];
    if (!previousSource) {
      return {
        ok: false,
        error: {
          code: "missingSource",
          message: `Pivot source "${source.id}" does not exist.`,
          sourceId: source.id,
        },
      };
    }

    const nextSource = {
      ...clonePivotSource(source),
      revision: previousSource.revision + 1,
    };
    const affectedPivotTables = Object.values(this.document.pivotTables)
      .filter((pivotTable) => pivotTable.sourceId === source.id);
    let resolvedSource: ResolvedPivotSource;
    try {
      resolvedSource = this.resolveSource(nextSource);
    } catch (error) {
      const refreshError = this.createRefreshError(error, {
        sourceId: source.id,
      });
      this.recordRefreshErrors(
        affectedPivotTables.map((pivotTable) => pivotTable.id),
        refreshError,
      );
      return { ok: false, error: refreshError };
    }
    const nextCache = createPivotSourceCacheState(resolvedSource);
    resolvedSource = nextCache.resolvedSource;

    const nextArtifacts = new Map<PivotTableId, ComputedPivotArtifacts>();
    const affectedPivotTableIds = new Set(
      affectedPivotTables.map((pivotTable) => pivotTable.id),
    );
    const proposedRegions: Array<{
      pivotTableId: PivotTableId;
      region: PivotGeneratedRegion;
    }> = [];
    for (const pivotTable of affectedPivotTables) {
      try {
        const artifacts = this.computeArtifacts(
          resolvedSource,
          pivotTable.definition,
          {
            sheetId: pivotTable.sheetId,
            anchor: pivotTable.anchor,
          },
          nextCache.sourceSnapshot,
        );
        const dependencyError = this.preflightDependencyCycle(
          resolvedSource,
          [
            artifacts.region,
            this.resultStates.get(pivotTable.id)?.region ?? null,
          ],
          {
            pivotTableId: pivotTable.id,
            sourceId: source.id,
          },
        );
        if (dependencyError) {
          this.recordRefreshErrors([pivotTable.id], dependencyError);
          return { ok: false, error: dependencyError };
        }
        const placementError = this.preflightPlacement(
          pivotTable.id,
          source.id,
          artifacts.region,
          {
            excludePivotTableIds: affectedPivotTableIds,
            proposedRegions,
            sourceOverride: nextSource,
          },
        );
        if (placementError) {
          this.recordRefreshErrors([pivotTable.id], placementError);
          return { ok: false, error: placementError };
        }
        nextArtifacts.set(pivotTable.id, artifacts);
        proposedRegions.push({
          pivotTableId: pivotTable.id,
          region: artifacts.region,
        });
      } catch (error) {
        const refreshError = this.createRefreshError(error, {
          pivotTableId: pivotTable.id,
          sourceId: source.id,
        });
        this.recordRefreshErrors([pivotTable.id], refreshError);
        return { ok: false, error: refreshError };
      }
    }

    const refreshedPivotTables: SpreadsheetPivotTable[] = [];
    this.host.updateDocument((document) => {
      document.pivotSources[source.id] = clonePivotSource(nextSource);
      this.sourceCaches.set(source.id, nextCache);
      for (const pivotTable of affectedPivotTables) {
        const nextPivotTable: SpreadsheetPivotTable = {
          ...pivotTable,
          definition: clonePivotDefinition(pivotTable.definition),
          resultRevision: pivotTable.resultRevision + 1,
        };
        const artifacts = nextArtifacts.get(pivotTable.id);
        if (!artifacts) continue;
        document.pivotTables[pivotTable.id] = nextPivotTable;
        this.resultStates.set(pivotTable.id, {
          pivotTableId: pivotTable.id,
          sourceRevision: nextSource.revision,
          resultRevision: nextPivotTable.resultRevision,
          sourceFields: artifacts.sourceFields,
          sourceMembers: artifacts.sourceMembers,
          result: artifacts.result,
          semanticIndex: artifacts.semanticIndex,
          layout: artifacts.layout,
          region: artifacts.region,
        });
        this.sourceSnapshots.set(pivotTable.id, artifacts.sourceSnapshot);
        this.synchronizePivotTableDependents(
          document,
          pivotTable.id,
          this.resultStates.get(pivotTable.id),
        );
        refreshedPivotTables.push(cloneSpreadsheetPivotTable(nextPivotTable));
      }
    }, { reapplyFilters: false });

    return {
      ok: true,
      source: clonePivotSource(nextSource),
      pivotTables: refreshedPivotTables,
    };
  }

  refreshAll(): PivotTableRefreshAllResult {
    this.cancelAutomaticRefreshTask();
    const pivotTables = this.getRefreshOrderedPivotTables();
    const missingSourcePivot = pivotTables.find(
      (pivotTable) => !this.document.pivotSources[pivotTable.sourceId],
    );
    if (missingSourcePivot) {
      const error: PivotRefreshError = {
        code: "missingSource",
        message: `Pivot source "${missingSourcePivot.sourceId}" does not exist.`,
        pivotTableId: missingSourcePivot.id,
        sourceId: missingSourcePivot.sourceId,
      };
      this.recordRefreshErrors([missingSourcePivot.id], error);
      return { ok: false, error };
    }
    return this.refreshSources(new Set(
      pivotTables.map((pivotTable) => pivotTable.sourceId),
    ));
  }

  refreshAllAsync(
    executor: PivotComputationExecutor,
  ): PivotTableRefreshAllTask {
    this.cancelAutomaticRefreshTask();
    const pivotTables = this.getRefreshOrderedPivotTables();
    const missingSourcePivot = pivotTables.find(
      (pivotTable) => !this.document.pivotSources[pivotTable.sourceId],
    );
    if (missingSourcePivot) {
      const error: PivotRefreshError = {
        code: "missingSource",
        message: `Pivot source "${missingSourcePivot.sourceId}" does not exist.`,
        pivotTableId: missingSourcePivot.id,
        sourceId: missingSourcePivot.sourceId,
      };
      this.recordRefreshErrors([missingSourcePivot.id], error);
      return this.createCompletedRefreshAllTask({ ok: false, error });
    }
    const task = this.beginDeferredRefreshSourcesComputation(
      new Set(pivotTables.map((pivotTable) => pivotTable.sourceId)),
      false,
      executor,
    );
    this.host.registerComputationTask(
      pivotTables.map((pivotTable) => pivotTable.id),
      task,
    );
    return task;
  }

  refreshAutomaticSources(): PivotTableRefreshAllResult {
    return this.refreshSources(getAutomaticPivotRefreshSourceIds({
      document: this.document,
      resultStates: this.resultStates,
      sourceCacheSnapshots: this.getSourceCacheSnapshots(),
      resolveSource: (source) => this.resolveSource(source),
    }));
  }

  scheduleAutomaticSourcesRefresh(
    dirtiness: PivotSourceDirtiness,
    executor: PivotComputationExecutor,
  ): void {
    const sourceIds = getDirtyAutomaticPivotRefreshSourceIds(
      this.document,
      dirtiness,
    );
    if (sourceIds.size === 0) return;

    const superseded = this.cancelAutomaticRefreshTask();
    this.scheduleAutomaticRefreshTask(
      new Set([
        ...sourceIds,
        ...(superseded?.sourceIds ?? []),
      ]),
      executor,
    );
  }

  /**
   * Starts the one automatic-refresh schedule owned by the orchestrator and
   * registers its lifecycle with the workbook engine. Automatic invalidations
   * replace it, explicit computations discard it, and topology changes capture
   * and restart it after mutation.
   */
  private scheduleAutomaticRefreshTask(
    sourceIds: ReadonlySet<PivotSourceId>,
    executor: PivotComputationExecutor,
  ): PivotTableRefreshAllTask {
    const task = this.beginDeferredRefreshSourcesComputation(
      sourceIds,
      true,
      executor,
    );
    const scheduled: ScheduledAutomaticPivotRefresh = {
      executor,
      sourceIds: new Set(sourceIds),
      task,
    };
    this.automaticRefresh = scheduled;
    this.host.registerComputationTask(
      this.getPivotTableIdsForSourceIds(sourceIds),
      task,
    );
    void task.result.then(() => {
      if (this.automaticRefresh === scheduled) {
        this.automaticRefresh = null;
      }
    });
    return task;
  }

  private cancelAutomaticRefreshTask(): ScheduledAutomaticPivotRefresh | null {
    const scheduled = this.automaticRefresh;
    if (!scheduled) return null;
    this.automaticRefresh = null;
    scheduled.task.cancel();
    return scheduled;
  }

  private replanAutomaticRefreshTask(
    scheduled: ScheduledAutomaticPivotRefresh | null,
  ): void {
    if (!scheduled) return;
    this.scheduleAutomaticRefreshTask(
      scheduled.sourceIds,
      scheduled.executor,
    );
  }

  private updatePivotTableTopology(
    mutation: (document: SpreadsheetDocumentState) => void,
    options?: PivotDocumentMutationOptions,
  ): void {
    const automaticRefresh = this.cancelAutomaticRefreshTask();
    try {
      this.host.updateDocument(mutation, options);
    } finally {
      this.replanAutomaticRefreshTask(automaticRefresh);
    }
  }

  private getPivotTableIdsForSourceIds(
    sourceIds: ReadonlySet<PivotSourceId>,
  ): PivotTableId[] {
    return this.getRefreshOrderedPivotTables()
      .filter((pivotTable) => sourceIds.has(pivotTable.sourceId))
      .map((pivotTable) => pivotTable.id);
  }

  private beginDeferredRefreshSourcesComputation(
    sourceIds: ReadonlySet<PivotSourceId>,
    skipUnchangedSources: boolean,
    executor: PivotComputationExecutor,
  ): PivotTableRefreshAllTask {
    let activeTask: PivotTableRefreshAllTask | null = null;
    let canceled = false;
    const result = Promise.resolve()
      .then(async (): Promise<PivotTableRefreshAllResult> => {
        if (canceled) return this.createCanceledRefreshAllResult();
        activeTask = this.beginRefreshSourcesComputation(
          sourceIds,
          skipUnchangedSources,
          executor,
        );
        if (canceled) activeTask.cancel();
        return activeTask.result;
      })
      .catch((error): PivotTableRefreshAllResult => (
        canceled
          ? this.createCanceledRefreshAllResult()
          : {
              ok: false,
              error: this.createExecutionRefreshError(error, {}),
            }
      ));
    return {
      cancel(): void {
        canceled = true;
        activeTask?.cancel();
      },
      result,
    };
  }

  private beginRefreshSourcesComputation(
    sourceIds: ReadonlySet<PivotSourceId>,
    skipUnchangedSources: boolean,
    executor: PivotComputationExecutor,
  ): PivotTableRefreshAllTask {
    const prepared = this.prepareRefreshSources(
      sourceIds,
      skipUnchangedSources,
    );
    if ("result" in prepared) {
      return this.createCompletedRefreshAllTask(prepared.result);
    }
    const batch = prepared.batch;
    if (batch.computations.length === 0) {
      return this.createCompletedRefreshAllTask({
        ok: true,
        sources: [],
        pivotTables: [],
      });
    }

    const executions: Array<ReturnType<PivotComputationExecutor["execute"]>> = [];
    try {
      for (const computation of batch.computations) {
        executions.push(executor.execute(computation.prepared.input));
      }
    } catch (error) {
      for (const execution of executions) execution.cancel();
      const computation = batch.computations[executions.length];
      const refreshError = this.createExecutionRefreshError(error, {
        pivotTableId: computation?.pivotTable.id,
        sourceId: computation?.pivotTable.sourceId,
      });
      if (computation) {
        this.recordRefreshErrors([computation.pivotTable.id], refreshError);
      }
      return this.createCompletedRefreshAllTask({
        ok: false,
        error: refreshError,
      });
    }

    let canceled = false;
    const result = Promise.all(executions.map((execution, index) => (
      execution.result.catch((error): never => {
        throw new PivotRefreshExecutionRejection(
          error,
          batch.computations[index]!,
        );
      })
    )))
      .then((outputs): PivotTableRefreshAllResult => {
        if (canceled) return this.createCanceledRefreshAllResult();
        return this.completeRefreshSourcesComputation(batch, outputs);
      })
      .catch((error): PivotTableRefreshAllResult => {
        const rejection = error instanceof PivotRefreshExecutionRejection
          ? error
          : null;
        const cause = rejection?.cause ?? error;
        if (canceled || cause instanceof PivotComputationCanceledError) {
          return this.createCanceledRefreshAllResult();
        }
        for (const execution of executions) execution.cancel();
        const computation = rejection?.computation ?? batch.computations[0];
        const refreshError = this.createExecutionRefreshError(cause, {
          pivotTableId: computation?.pivotTable.id,
          sourceId: computation?.pivotTable.sourceId,
        });
        if (computation) {
          this.recordRefreshErrors([computation.pivotTable.id], refreshError);
        }
        return { ok: false, error: refreshError };
      });

    return {
      cancel(): void {
        canceled = true;
        for (const execution of executions) execution.cancel();
      },
      result,
    };
  }

  private prepareRefreshSources(
    sourceIds: ReadonlySet<PivotSourceId>,
    skipUnchangedSources: boolean,
  ):
    | { batch: PreparedPivotRefreshBatch }
    | { result: PivotTableRefreshAllResult } {
    const planned = preparePivotRefreshSourcePlan({
      document: this.document,
      resultStates: this.resultStates,
      sourceCacheSnapshots: this.getSourceCacheSnapshots(),
      resolveSource: (source) => this.resolveSource(source),
    }, sourceIds, skipUnchangedSources);
    if (!planned.ok) {
      const refreshError = this.createRefreshError(planned.cause, {
        sourceId: planned.sourceId,
      });
      this.recordRefreshErrors(planned.pivotTableIds, refreshError);
      return { result: { ok: false, error: refreshError } };
    }
    const {
      nextSources,
      pivotTables,
      resolvedSources,
    } = planned.plan;
    const sourceCaches = new Map(
      [...resolvedSources].map(([sourceId, resolvedSource]) => [
        sourceId,
        createPivotSourceCacheState(resolvedSource),
      ]),
    );
    const computations = pivotTables.map((pivotTable) => {
      const cache = sourceCaches.get(pivotTable.sourceId)!;
      const resolvedSource = cache.resolvedSource;
      return {
        pivotTable: cloneSpreadsheetPivotTable(pivotTable),
        resolvedSource,
        prepared: this.prepareArtifactComputation(
          resolvedSource,
          pivotTable.definition,
          {
            sheetId: pivotTable.sheetId,
            anchor: pivotTable.anchor,
          },
          cache.sourceSnapshot,
        ),
      };
    });
    return {
      batch: {
        documentRevision: this.host.getDocumentRevision(),
        locale: this.host.getLocale(),
        nextSources,
        sourceCaches,
        pivotTables,
        computations,
        resolvedSources: new Map(
          [...sourceCaches].map(([sourceId, cache]) => [
            sourceId,
            cache.resolvedSource,
          ]),
        ),
      },
    };
  }

  private completeRefreshSourcesComputation(
    batch: PreparedPivotRefreshBatch,
    outputs: readonly PivotComputationOutput[],
  ): PivotTableRefreshAllResult {
    if (
      this.host.getLocale() !== batch.locale
      || (
        this.host.getDocumentRevision() !== batch.documentRevision
        && !this.isRefreshBatchDependencySnapshotCurrent(batch)
      )
    ) {
      return {
        ok: false,
        error: {
          code: "staleComputation",
          message: "PivotTable refresh batch became stale before commit.",
        },
      };
    }

    const nextArtifacts = new Map<PivotTableId, ComputedPivotArtifacts>();
    for (let index = 0; index < batch.computations.length; index += 1) {
      const computation = batch.computations[index]!;
      try {
        nextArtifacts.set(
          computation.pivotTable.id,
          this.completeArtifactComputation(
            computation.prepared,
            outputs[index]!,
          ),
        );
      } catch (error) {
        const refreshError = this.createRefreshError(error, {
          pivotTableId: computation.pivotTable.id,
          sourceId: computation.pivotTable.sourceId,
        });
        this.recordRefreshErrors([computation.pivotTable.id], refreshError);
        return { ok: false, error: refreshError };
      }
    }

    const proposedRegions = batch.pivotTables.flatMap((pivotTable) => {
      const artifacts = nextArtifacts.get(pivotTable.id);
      return artifacts
        ? [{ pivotTableId: pivotTable.id, region: artifacts.region }]
        : [];
    });
    const refreshedPivotTableIds = new Set(
      batch.pivotTables.map((pivotTable) => pivotTable.id),
    );
    const acceptedRegions: typeof proposedRegions = [];
    for (const pivotTable of batch.pivotTables) {
      const artifacts = nextArtifacts.get(pivotTable.id);
      const resolvedSource = batch.resolvedSources.get(pivotTable.sourceId);
      const nextSource = batch.nextSources.get(pivotTable.sourceId);
      if (!artifacts || !resolvedSource || !nextSource) continue;
      const dependencyError = this.preflightDependencyCycle(
        resolvedSource,
        proposedRegions.map((candidate) => candidate.region),
        {
          pivotTableId: pivotTable.id,
          sourceId: pivotTable.sourceId,
        },
      );
      const placementError = dependencyError ?? this.preflightPlacement(
        pivotTable.id,
        pivotTable.sourceId,
        artifacts.region,
        {
          excludePivotTableIds: refreshedPivotTableIds,
          proposedRegions: acceptedRegions,
          sourceOverride: nextSource,
        },
      );
      if (placementError) {
        this.recordRefreshErrors([pivotTable.id], placementError);
        return { ok: false, error: placementError };
      }
      acceptedRegions.push({
        pivotTableId: pivotTable.id,
        region: artifacts.region,
      });
    }

    const refreshedPivotTables: SpreadsheetPivotTable[] = [];
    this.host.updateDocument((document) => {
      for (const source of batch.nextSources.values()) {
        document.pivotSources[source.id] = clonePivotSource(source);
        const cache = batch.sourceCaches.get(source.id);
        if (cache) this.sourceCaches.set(source.id, cache);
      }
      for (const pivotTable of batch.pivotTables) {
        const artifacts = nextArtifacts.get(pivotTable.id);
        const source = batch.nextSources.get(pivotTable.sourceId);
        if (!artifacts || !source) continue;
        const nextPivotTable: SpreadsheetPivotTable = {
          ...pivotTable,
          definition: clonePivotDefinition(pivotTable.definition),
          resultRevision: pivotTable.resultRevision + 1,
        };
        const nextResultState: PivotTableResultState = {
          pivotTableId: pivotTable.id,
          sourceRevision: source.revision,
          resultRevision: nextPivotTable.resultRevision,
          sourceFields: artifacts.sourceFields,
          sourceMembers: artifacts.sourceMembers,
          result: artifacts.result,
          semanticIndex: artifacts.semanticIndex,
          layout: artifacts.layout,
          region: artifacts.region,
        };
        document.pivotTables[pivotTable.id] = cloneSpreadsheetPivotTable(
          nextPivotTable,
        );
        this.resultStates.set(pivotTable.id, nextResultState);
        this.sourceSnapshots.set(pivotTable.id, artifacts.sourceSnapshot);
        this.synchronizePivotTableDependents(
          document,
          pivotTable.id,
          nextResultState,
        );
        refreshedPivotTables.push(cloneSpreadsheetPivotTable(nextPivotTable));
      }
    }, {
      reapplyFilters: false,
      refreshAutomaticPivotSources: false,
    });

    return {
      ok: true,
      sources: [...batch.nextSources.values()].map(clonePivotSource),
      pivotTables: refreshedPivotTables,
    };
  }

  private isRefreshBatchDependencySnapshotCurrent(
    batch: PreparedPivotRefreshBatch,
  ): boolean {
    for (const pivotTable of batch.pivotTables) {
      const currentPivotTable = this.document.pivotTables[pivotTable.id];
      if (
        !currentPivotTable
        || JSON.stringify(currentPivotTable) !== JSON.stringify(pivotTable)
      ) {
        return false;
      }
    }
    for (const [sourceId, source] of batch.nextSources) {
      const currentSource = this.document.pivotSources[sourceId];
      const resolvedSource = batch.resolvedSources.get(sourceId);
      if (
        !currentSource
        || !resolvedSource
        || !haveSamePivotSourceDependencies(currentSource, source)
      ) {
        return false;
      }
      try {
        if (!haveSameResolvedPivotSourceDependencies(
          this.resolveSource(currentSource),
          resolvedSource,
        )) {
          return false;
        }
      } catch {
        return false;
      }
    }
    return true;
  }

  private createCanceledRefreshAllResult(): PivotTableRefreshAllResult {
    return {
      ok: false,
      error: {
        code: "computationCanceled",
        message: "PivotTable refresh batch was canceled.",
      },
    };
  }

  private createPivotRefreshResultFromBatch(
    requestedPivotTable: SpreadsheetPivotTable,
    result: PivotTableRefreshAllResult,
  ): PivotTableRefreshResult {
    if (result.ok) {
      const pivotTable = result.pivotTables.find(
        (candidate) => candidate.id === requestedPivotTable.id,
      );
      const resultState = this.resultStates.get(requestedPivotTable.id);
      if (pivotTable && resultState) {
        return {
          ok: true,
          pivotTable: cloneSpreadsheetPivotTable(pivotTable),
          resultState: clonePivotTableResultState(resultState),
        };
      }
      return this.createUncommittedRefreshFailure(requestedPivotTable, {
        code: "staleComputation",
        message: "The shared PivotSource refresh completed without the requested PivotTable.",
        pivotTableId: requestedPivotTable.id,
        sourceId: requestedPivotTable.sourceId,
      });
    }

    const currentPivotTable = this.resolve(requestedPivotTable.id)
      ?? requestedPivotTable;
    const previousResultState = this.resultStates.get(requestedPivotTable.id);
    return {
      ok: false,
      error: {
        ...result.error,
        ...(result.error.blockingRegion
          ? {
              blockingRegion: clonePivotBlockingRegion(
                result.error.blockingRegion,
              ),
            }
          : {}),
      },
      pivotTable: cloneSpreadsheetPivotTable(currentPivotTable),
      ...(previousResultState
        ? { previousResultState: clonePivotTableResultState(previousResultState) }
        : {}),
    };
  }

  private createCompletedRefreshAllTask(
    result: PivotTableRefreshAllResult,
  ): PivotTableRefreshAllTask {
    return {
      cancel(): void {},
      result: Promise.resolve(result),
    };
  }

  private refreshSources(
    sourceIds: ReadonlySet<PivotSourceId>,
  ): PivotTableRefreshAllResult {
    if (sourceIds.size === 0) {
      return { ok: true, sources: [], pivotTables: [] };
    }
    const pivotTables = this.getRefreshOrderedPivotTables().filter(
      (pivotTable) => sourceIds.has(pivotTable.sourceId),
    );
    const nextSources = new Map<PivotSourceId, PivotSource>();
    const nextCaches = new Map<PivotSourceId, PivotSourceCacheState>();
    const resolvedSources = new Map<PivotSourceId, ResolvedPivotSource>();
    for (const sourceId of [...sourceIds].sort()) {
      const source = this.document.pivotSources[sourceId];
      if (!source) continue;
      const nextSource = {
        ...clonePivotSource(source),
        revision: source.revision + 1,
      };
      try {
        const cache = createPivotSourceCacheState(
          this.resolveSource(nextSource),
        );
        nextCaches.set(sourceId, cache);
        resolvedSources.set(sourceId, cache.resolvedSource);
        nextSources.set(sourceId, nextSource);
      } catch (error) {
        const refreshError = this.createRefreshError(error, { sourceId });
        this.recordRefreshErrors(
          pivotTables
            .filter((pivotTable) => pivotTable.sourceId === sourceId)
            .map((pivotTable) => pivotTable.id),
          refreshError,
        );
        return { ok: false, error: refreshError };
      }
    }

    const nextArtifacts = new Map<PivotTableId, ComputedPivotArtifacts>();
    for (const pivotTable of pivotTables) {
      const resolvedSource = resolvedSources.get(pivotTable.sourceId);
      if (!resolvedSource) continue;
      try {
        nextArtifacts.set(pivotTable.id, this.computeArtifacts(
          resolvedSource,
          pivotTable.definition,
          {
            sheetId: pivotTable.sheetId,
            anchor: pivotTable.anchor,
          },
          nextCaches.get(pivotTable.sourceId)?.sourceSnapshot,
        ));
      } catch (error) {
        const refreshError = this.createRefreshError(error, {
          pivotTableId: pivotTable.id,
          sourceId: pivotTable.sourceId,
        });
        this.recordRefreshErrors([pivotTable.id], refreshError);
        return { ok: false, error: refreshError };
      }
    }

    const proposedRegions = pivotTables.flatMap((pivotTable) => {
      const artifacts = nextArtifacts.get(pivotTable.id);
      return artifacts
        ? [{ pivotTableId: pivotTable.id, region: artifacts.region }]
        : [];
    });
    const refreshedPivotTableIds = new Set(
      pivotTables.map((pivotTable) => pivotTable.id),
    );
    const acceptedRegions: typeof proposedRegions = [];
    for (const pivotTable of pivotTables) {
      const artifacts = nextArtifacts.get(pivotTable.id);
      const resolvedSource = resolvedSources.get(pivotTable.sourceId);
      const nextSource = nextSources.get(pivotTable.sourceId);
      if (!artifacts || !resolvedSource || !nextSource) continue;
      const dependencyError = this.preflightDependencyCycle(
        resolvedSource,
        proposedRegions.map((candidate) => candidate.region),
        {
          pivotTableId: pivotTable.id,
          sourceId: pivotTable.sourceId,
        },
      );
      const placementError = dependencyError ?? this.preflightPlacement(
        pivotTable.id,
        pivotTable.sourceId,
        artifacts.region,
        {
          excludePivotTableIds: refreshedPivotTableIds,
          proposedRegions: acceptedRegions,
          sourceOverride: nextSource,
        },
      );
      if (placementError) {
        this.recordRefreshErrors([pivotTable.id], placementError);
        return { ok: false, error: placementError };
      }
      acceptedRegions.push({
        pivotTableId: pivotTable.id,
        region: artifacts.region,
      });
    }

    const refreshedPivotTables: SpreadsheetPivotTable[] = [];
    this.host.updateDocument((document) => {
      for (const source of nextSources.values()) {
        document.pivotSources[source.id] = clonePivotSource(source);
        const cache = nextCaches.get(source.id);
        if (cache) this.sourceCaches.set(source.id, cache);
      }
      for (const pivotTable of pivotTables) {
        const artifacts = nextArtifacts.get(pivotTable.id);
        const source = nextSources.get(pivotTable.sourceId);
        if (!artifacts || !source) continue;
        const nextPivotTable: SpreadsheetPivotTable = {
          ...pivotTable,
          definition: clonePivotDefinition(pivotTable.definition),
          resultRevision: pivotTable.resultRevision + 1,
        };
        const nextResultState: PivotTableResultState = {
          pivotTableId: pivotTable.id,
          sourceRevision: source.revision,
          resultRevision: nextPivotTable.resultRevision,
          sourceFields: artifacts.sourceFields,
          sourceMembers: artifacts.sourceMembers,
          result: artifacts.result,
          semanticIndex: artifacts.semanticIndex,
          layout: artifacts.layout,
          region: artifacts.region,
        };
        document.pivotTables[pivotTable.id] = cloneSpreadsheetPivotTable(
          nextPivotTable,
        );
        this.resultStates.set(pivotTable.id, nextResultState);
        this.sourceSnapshots.set(pivotTable.id, artifacts.sourceSnapshot);
        this.synchronizePivotTableDependents(
          document,
          pivotTable.id,
          nextResultState,
        );
        refreshedPivotTables.push(cloneSpreadsheetPivotTable(nextPivotTable));
      }
    }, {
      reapplyFilters: false,
      refreshAutomaticPivotSources: false,
    });

    return {
      ok: true,
      sources: [...nextSources.values()].map(clonePivotSource),
      pivotTables: refreshedPivotTables,
    };
  }

  private getRefreshOrderedPivotTables(): SpreadsheetPivotTable[] {
    return getRefreshOrderedPivotTables(this.document);
  }

  removeSource(sourceId: PivotSourceId): boolean {
    if (!this.document.pivotSources[sourceId]) return false;
    if (
      Object.values(this.document.pivotTables).some(
        (pivotTable) => pivotTable.sourceId === sourceId,
      )
    ) {
      return false;
    }

    this.host.updateDocument((document) => {
      delete document.pivotSources[sourceId];
      this.sourceCaches.delete(sourceId);
    }, { recalc: false, reapplyFilters: false });
    return true;
  }

  create(input: CreatePivotTableInput): PivotTableRefreshResult {
    const source = this.document.pivotSources[input.sourceId];
    if (!source) {
      return {
        ok: false,
        error: {
          code: "missingSource",
          message: `Pivot source "${input.sourceId}" does not exist.`,
          sourceId: input.sourceId,
        },
      };
    }

    const name = input.name?.trim() || this.nextDefaultName();
    const nameError = this.validateName(name);
    if (nameError) return { ok: false, error: nameError };

    const definition = clonePivotDefinition(input.definition);
    let artifacts: ComputedPivotArtifacts;
    let sourceCache: PivotSourceCacheState;
    try {
      sourceCache = this.resolveSourceCache(source);
      const resolvedSource = sourceCache.resolvedSource;
      artifacts = this.computeArtifacts(resolvedSource, definition, {
        sheetId: input.sheetId,
        anchor: input.anchor,
      }, sourceCache.sourceSnapshot);
      const dependencyError = this.preflightDependencyCycle(
        resolvedSource,
        [artifacts.region],
        { sourceId: input.sourceId },
      );
      if (dependencyError) {
        return { ok: false, error: dependencyError };
      }
    } catch (error) {
      return {
        ok: false,
        error: this.createRefreshError(error, {
          sourceId: input.sourceId,
        }),
      };
    }

    const placementError = this.preflightPlacement(
      undefined,
      input.sourceId,
      artifacts.region,
    );
    if (placementError) return { ok: false, error: placementError };

    const pivotTable: SpreadsheetPivotTable = {
      id: this.nextId(),
      name,
      sourceId: input.sourceId,
      sheetId: input.sheetId,
      anchor: { ...input.anchor },
      definition,
      resultRevision: 1,
    };
    const resultState: PivotTableResultState = {
      pivotTableId: pivotTable.id,
      sourceRevision: source.revision,
      resultRevision: pivotTable.resultRevision,
      sourceFields: artifacts.sourceFields,
      sourceMembers: artifacts.sourceMembers,
      result: artifacts.result,
      semanticIndex: artifacts.semanticIndex,
      layout: artifacts.layout,
      region: artifacts.region,
    };
    this.updatePivotTableTopology((document) => {
      document.pivotTables[pivotTable.id] = cloneSpreadsheetPivotTable(pivotTable);
      this.sourceCaches.set(source.id, sourceCache);
      this.resultStates.set(pivotTable.id, resultState);
      this.sourceSnapshots.set(pivotTable.id, artifacts.sourceSnapshot);
      this.synchronizePivotTableDependents(
        document,
        pivotTable.id,
        resultState,
      );
    }, { reapplyFilters: false });

    return {
      ok: true,
      pivotTable: cloneSpreadsheetPivotTable(pivotTable),
      resultState: clonePivotTableResultState(resultState),
    };
  }

  get(pivotTableIdOrName: string): SpreadsheetPivotTable | undefined {
    const pivotTable = this.resolve(pivotTableIdOrName);
    return pivotTable ? cloneSpreadsheetPivotTable(pivotTable) : undefined;
  }

  getAll(): Record<PivotTableId, SpreadsheetPivotTable> {
    return cloneSpreadsheetPivotTables(this.document.pivotTables);
  }

  getResultState(
    pivotTableIdOrName: string,
  ): PivotTableResultState | undefined {
    const pivotTable = this.resolve(pivotTableIdOrName);
    if (!pivotTable) return undefined;
    const resultState = this.resultStates.get(pivotTable.id);
    return resultState ? clonePivotTableResultState(resultState) : undefined;
  }

  getResultWindow(
    pivotTableIdOrName: string,
    query?: PivotTableResultWindowQuery,
  ): PivotTableResultWindow | undefined {
    const pivotTable = this.resolve(pivotTableIdOrName);
    if (!pivotTable) return undefined;
    const resultState = this.resultStates.get(pivotTable.id);
    return resultState
      ? createPivotTableResultWindow(resultState, query)
      : undefined;
  }

  getRuntimeResultStateSnapshot(
    pivotTableId: PivotTableId,
  ): PivotTableResultState | undefined {
    const resultState = this.resultStates.get(pivotTableId);
    return resultState ? clonePivotTableResultState(resultState) : undefined;
  }

  createRuntimeSnapshot(): PivotRuntimeSnapshot {
    return {
      counter: this.counter,
      resultStates: new Map(
        [...this.resultStates].map(([id, state]) => [
          id,
          clonePivotTableResultState(state),
        ]),
      ),
      sourceCaches: new Map(
        [...this.sourceCaches].map(([id, cache]) => [
          id,
          createPivotSourceCacheState(cache.resolvedSource),
        ]),
      ),
      sourceSnapshots: new Map(
        [...this.sourceSnapshots].map(([id, snapshot]) => [
          id,
          clonePivotTableSourceSnapshot(snapshot),
        ]),
      ),
    };
  }

  restoreRuntimeSnapshot(snapshot: PivotRuntimeSnapshot): void {
    this.counter = snapshot.counter;
    this.resultStates = new Map(
      [...snapshot.resultStates].map(([id, state]) => [
        id,
        clonePivotTableResultState(state),
      ]),
    );
    this.sourceCaches = new Map(
      [...snapshot.sourceCaches].map(([id, cache]) => [
        id,
        createPivotSourceCacheState(cache.resolvedSource),
      ]),
    );
    this.sourceSnapshots = new Map(
      [...snapshot.sourceSnapshots].map(([id, sourceSnapshot]) => [
        id,
        clonePivotTableSourceSnapshot(sourceSnapshot),
      ]),
    );
  }

  replaceRuntimeResultStates(
    resultStates: ReadonlyMap<PivotTableId, PivotTableResultState>,
  ): void {
    this.resultStates = new Map(
      Array.from(resultStates, ([pivotTableId, resultState]) => [
        pivotTableId,
        clonePivotTableResultState(resultState),
      ]),
    );
    const retainedPivotTableIds = new Set(resultStates.keys());
    for (const pivotTableId of this.sourceSnapshots.keys()) {
      if (!retainedPivotTableIds.has(pivotTableId)) {
        this.sourceSnapshots.delete(pivotTableId);
      }
    }
  }

  removeRuntimeResultStates(pivotTableIds: Iterable<PivotTableId>): void {
    for (const pivotTableId of pivotTableIds) {
      this.resultStates.delete(pivotTableId);
      this.sourceSnapshots.delete(pivotTableId);
    }
  }

  refresh(pivotTableIdOrName: string): PivotTableRefreshResult {
    const pivotTable = this.resolve(pivotTableIdOrName);
    if (!pivotTable) {
      return {
        ok: false,
        error: {
          code: "missingPivotTable",
          message: `PivotTable "${pivotTableIdOrName}" does not exist.`,
        },
      };
    }
    this.cancelAutomaticRefreshTask();
    const source = this.document.pivotSources[pivotTable.sourceId];
    if (!source) {
      return this.failRefresh(pivotTable, {
        code: "missingSource",
        message: `Pivot source "${pivotTable.sourceId}" does not exist.`,
        pivotTableId: pivotTable.id,
        sourceId: pivotTable.sourceId,
      });
    }
    return this.createPivotRefreshResultFromBatch(
      pivotTable,
      this.refreshSources(new Set([source.id])),
    );
  }

  refreshAsync(
    pivotTableIdOrName: string,
    executor: PivotComputationExecutor,
  ): PivotTableRefreshTask {
    const pivotTable = this.resolve(pivotTableIdOrName);
    if (!pivotTable) {
      return this.createCompletedRefreshTask({
        ok: false,
        error: {
          code: "missingPivotTable",
          message: `PivotTable "${pivotTableIdOrName}" does not exist.`,
        },
      });
    }
    this.cancelAutomaticRefreshTask();
    const source = this.document.pivotSources[pivotTable.sourceId];
    if (!source) {
      return this.createCompletedRefreshTask(this.failRefresh(pivotTable, {
        code: "missingSource",
        message: `Pivot source "${pivotTable.sourceId}" does not exist.`,
        pivotTableId: pivotTable.id,
        sourceId: pivotTable.sourceId,
      }));
    }
    const batchTask = this.beginRefreshSourcesComputation(
      new Set([source.id]),
      false,
      executor,
    );
    const task: PivotTableRefreshTask = {
      cancel: () => batchTask.cancel(),
      result: batchTask.result.then((result) => (
        this.createPivotRefreshResultFromBatch(pivotTable, result)
      )),
    };
    this.host.registerComputationTask(
      this.getPivotTableIdsForSourceIds(new Set([source.id])),
      task,
    );
    return task;
  }

  updateDefinition(
    pivotTableIdOrName: string,
    definition: PivotDefinition,
    commitMutation?: (document: SpreadsheetDocumentState) => void,
  ): PivotTableRefreshResult {
    const pivotTable = this.resolve(pivotTableIdOrName);
    if (!pivotTable) {
      return {
        ok: false,
        error: {
          code: "missingPivotTable",
          message: `PivotTable "${pivotTableIdOrName}" does not exist.`,
        },
      };
    }
    this.cancelAutomaticRefreshTask();
    const source = this.document.pivotSources[pivotTable.sourceId];
    if (!source) {
      return this.failRefresh(pivotTable, {
        code: "missingSource",
        message: `Pivot source "${pivotTable.sourceId}" does not exist.`,
        pivotTableId: pivotTable.id,
        sourceId: pivotTable.sourceId,
      });
    }

    const nextDefinition = clonePivotDefinition(definition);
    try {
      const sourceCache = this.resolveSourceCache(source);
      const resolvedSource = sourceCache.resolvedSource;
      const artifacts = this.computeArtifacts(
        resolvedSource,
        nextDefinition,
        {
          sheetId: pivotTable.sheetId,
          anchor: pivotTable.anchor,
        },
        sourceCache.sourceSnapshot,
      );
      const dependencyError = this.preflightDependencyCycle(
        resolvedSource,
        [
          artifacts.region,
          this.resultStates.get(pivotTable.id)?.region ?? null,
        ],
        {
          pivotTableId: pivotTable.id,
          sourceId: pivotTable.sourceId,
        },
      );
      if (dependencyError) {
        return this.failRefresh(pivotTable, dependencyError);
      }
      const placementError = this.preflightPlacement(
        pivotTable.id,
        pivotTable.sourceId,
        artifacts.region,
        { excludePivotTableIds: new Set([pivotTable.id]) },
      );
      if (placementError) {
        return this.failRefresh(pivotTable, placementError);
      }
      return this.commitResult(
        pivotTable,
        nextDefinition,
        artifacts,
        sourceCache,
        commitMutation,
      );
    } catch (error) {
      return this.failRefresh(
        pivotTable,
        this.createRefreshError(error, {
          pivotTableId: pivotTable.id,
          sourceId: pivotTable.sourceId,
        }),
      );
    }
  }

  updateDefinitionsAtomically(
    definitions: ReadonlyMap<PivotTableId, PivotDefinition>,
    commitMutation?: (document: SpreadsheetDocumentState) => void,
  ): PivotTableDefinitionBatchResult {
    if (definitions.size === 0) {
      return { ok: true, pivotTables: [] };
    }
    this.cancelAutomaticRefreshTask();

    const sourceCaches = new Map<PivotSourceId, PivotSourceCacheState>();
    const prepared: PreparedPivotDefinitionUpdate[] = [];
    for (const [pivotTableId, definition] of [...definitions].sort(
      ([left], [right]) => left.localeCompare(right),
    )) {
      const pivotTable = this.document.pivotTables[pivotTableId];
      if (!pivotTable) {
        return {
          ok: false,
          error: {
            code: "missingPivotTable",
            message: `PivotTable "${pivotTableId}" does not exist.`,
            pivotTableId,
          },
        };
      }
      const source = this.document.pivotSources[pivotTable.sourceId];
      if (!source) {
        const error: PivotRefreshError = {
          code: "missingSource",
          message: `Pivot source "${pivotTable.sourceId}" does not exist.`,
          pivotTableId,
          sourceId: pivotTable.sourceId,
        };
        this.recordRefreshErrors([pivotTableId], error);
        return { ok: false, error };
      }

      try {
        const sourceCache = sourceCaches.get(source.id)
          ?? this.resolveSourceCache(source);
        sourceCaches.set(source.id, sourceCache);
        const nextDefinition = clonePivotDefinition(definition);
        prepared.push({
          artifacts: this.computeArtifacts(
            sourceCache.resolvedSource,
            nextDefinition,
            {
              sheetId: pivotTable.sheetId,
              anchor: pivotTable.anchor,
            },
            sourceCache.sourceSnapshot,
          ),
          definition: nextDefinition,
          pivotTable: cloneSpreadsheetPivotTable(pivotTable),
          sourceCache,
        });
      } catch (cause) {
        const error = this.createRefreshError(cause, {
          pivotTableId,
          sourceId: pivotTable.sourceId,
        });
        this.recordRefreshErrors([pivotTableId], error);
        return { ok: false, error };
      }
    }

    return this.commitDefinitionUpdatesAtomically(prepared, commitMutation);
  }

  updateDefinitionsAtomicallyAsync(
    definitions: ReadonlyMap<PivotTableId, PivotDefinition>,
    executor: PivotComputationExecutor,
    commitMutation?: (document: SpreadsheetDocumentState) => void,
    commitPrecondition?: (document: SpreadsheetDocumentState) => boolean,
  ): PivotTableDefinitionBatchTask {
    if (definitions.size === 0) {
      return this.createCompletedDefinitionBatchTask({
        ok: true,
        pivotTables: [],
      });
    }
    this.cancelAutomaticRefreshTask();

    const sourceCaches = new Map<PivotSourceId, PivotSourceCacheState>();
    const prepared: PreparedAsyncPivotDefinitionUpdate[] = [];
    for (const [pivotTableId, definition] of [...definitions].sort(
      ([left], [right]) => left.localeCompare(right),
    )) {
      const pivotTable = this.document.pivotTables[pivotTableId];
      if (!pivotTable) {
        return this.createCompletedDefinitionBatchTask({
          ok: false,
          error: {
            code: "missingPivotTable",
            message: `PivotTable "${pivotTableId}" does not exist.`,
            pivotTableId,
          },
        });
      }
      const source = this.document.pivotSources[pivotTable.sourceId];
      if (!source) {
        const error: PivotRefreshError = {
          code: "missingSource",
          message: `Pivot source "${pivotTable.sourceId}" does not exist.`,
          pivotTableId,
          sourceId: pivotTable.sourceId,
        };
        this.recordRefreshErrors([pivotTableId], error);
        return this.createCompletedDefinitionBatchTask({ ok: false, error });
      }
      try {
        const sourceCache = sourceCaches.get(source.id)
          ?? this.resolveSourceCache(source);
        sourceCaches.set(source.id, sourceCache);
        const nextDefinition = clonePivotDefinition(definition);
        prepared.push({
          definition: nextDefinition,
          pivotTable: cloneSpreadsheetPivotTable(pivotTable),
          prepared: this.prepareArtifactComputation(
            sourceCache.resolvedSource,
            nextDefinition,
            {
              sheetId: pivotTable.sheetId,
              anchor: pivotTable.anchor,
            },
            sourceCache.sourceSnapshot,
          ),
          source: clonePivotSource(source),
          sourceCache,
        });
      } catch (cause) {
        const error = this.createRefreshError(cause, {
          pivotTableId,
          sourceId: pivotTable.sourceId,
        });
        this.recordRefreshErrors([pivotTableId], error);
        return this.createCompletedDefinitionBatchTask({ ok: false, error });
      }
    }

    const executions: ReturnType<PivotComputationExecutor["execute"]>[] = [];
    try {
      for (const candidate of prepared) {
        executions.push(executor.execute(candidate.prepared.input));
      }
    } catch (cause) {
      for (const execution of executions) execution.cancel();
      const candidate = prepared[executions.length]!;
      const error = this.createExecutionRefreshError(cause, {
        pivotTableId: candidate.pivotTable.id,
        sourceId: candidate.pivotTable.sourceId,
      });
      this.recordRefreshErrors([candidate.pivotTable.id], error);
      return this.createCompletedDefinitionBatchTask({ ok: false, error });
    }

    const documentRevision = this.host.getDocumentRevision();
    const localeDependencySnapshot = this.host.getLocale();
    let canceled = false;
    const result = Promise.all(executions.map((execution, index) => (
      execution.result.catch((cause) => {
        throw new PivotDefinitionBatchExecutionRejection(
          cause,
          prepared[index]!,
        );
      })
    )))
      .then((computedResults): PivotTableDefinitionBatchResult => {
        const first = prepared[0]!;
        if (canceled) {
          return {
            ok: false,
            error: {
              code: "computationCanceled",
              message: "PivotTable computation was canceled.",
              pivotTableId: first.pivotTable.id,
              sourceId: first.pivotTable.sourceId,
            },
          };
        }
        if (
          this.host.getLocale() !== localeDependencySnapshot
          || (
            this.host.getDocumentRevision() !== documentRevision
            && prepared.some((candidate) => !this.isComputationDependencySnapshotCurrent(
              candidate.pivotTable,
              candidate.source,
            ))
          )
        ) {
          return {
            ok: false,
            error: {
              code: "staleComputation",
              message: "PivotTable computation became stale before commit.",
              pivotTableId: first.pivotTable.id,
              sourceId: first.pivotTable.sourceId,
            },
          };
        }
        const completed = prepared.map((candidate, index): PreparedPivotDefinitionUpdate => ({
          artifacts: this.completeArtifactComputation(
            candidate.prepared,
            computedResults[index]!,
          ),
          definition: candidate.definition,
          pivotTable: candidate.pivotTable,
          sourceCache: candidate.sourceCache,
        }));
        return this.commitDefinitionUpdatesAtomically(
          completed,
          commitMutation,
          commitPrecondition,
        );
      })
      .catch((cause): PivotTableDefinitionBatchResult => {
        for (const execution of executions) execution.cancel();
        const candidate = cause instanceof PivotDefinitionBatchExecutionRejection
          ? cause.candidate
          : prepared[0]!;
        const executionCause = cause instanceof PivotDefinitionBatchExecutionRejection
          ? cause.cause
          : cause;
        if (canceled || executionCause instanceof PivotComputationCanceledError) {
          return {
            ok: false,
            error: {
              code: "computationCanceled",
              message: "PivotTable computation was canceled.",
              pivotTableId: candidate.pivotTable.id,
              sourceId: candidate.pivotTable.sourceId,
            },
          };
        }
        const error = this.createExecutionRefreshError(executionCause, {
          pivotTableId: candidate.pivotTable.id,
          sourceId: candidate.pivotTable.sourceId,
        });
        this.recordRefreshErrors(
          prepared.map((item) => item.pivotTable.id),
          error,
        );
        return { ok: false, error };
      });
    const task: PivotTableDefinitionBatchTask = {
      cancel(): void {
        canceled = true;
        for (const execution of executions) execution.cancel();
      },
      result,
    };
    this.host.registerComputationTask(
      prepared.map((candidate) => candidate.pivotTable.id),
      task,
    );
    return task;
  }

  private commitDefinitionUpdatesAtomically(
    prepared: readonly PreparedPivotDefinitionUpdate[],
    commitMutation?: (document: SpreadsheetDocumentState) => void,
    commitPrecondition?: (document: SpreadsheetDocumentState) => boolean,
  ): PivotTableDefinitionBatchResult {
    if (commitPrecondition && !commitPrecondition(this.document)) {
      const first = prepared[0]!;
      return {
        ok: false,
        error: {
          code: "staleComputation",
          message: "PivotTable mutation target changed before commit.",
          pivotTableId: first.pivotTable.id,
          sourceId: first.pivotTable.sourceId,
        },
      };
    }
    const proposedRegions = prepared.map((candidate) => ({
      pivotTableId: candidate.pivotTable.id,
      region: candidate.artifacts.region,
    }));
    const updatedPivotTableIds = new Set(
      prepared.map((candidate) => candidate.pivotTable.id),
    );
    const acceptedRegions: typeof proposedRegions = [];
    for (const candidate of prepared) {
      const dependencyError = this.preflightDependencyCycle(
        candidate.sourceCache.resolvedSource,
        [
          ...proposedRegions.map((proposed) => proposed.region),
          this.resultStates.get(candidate.pivotTable.id)?.region ?? null,
        ],
        {
          pivotTableId: candidate.pivotTable.id,
          sourceId: candidate.pivotTable.sourceId,
        },
      );
      const placementError = dependencyError ?? this.preflightPlacement(
        candidate.pivotTable.id,
        candidate.pivotTable.sourceId,
        candidate.artifacts.region,
        {
          excludePivotTableIds: updatedPivotTableIds,
          proposedRegions: acceptedRegions,
        },
      );
      if (placementError) {
        this.recordRefreshErrors([candidate.pivotTable.id], placementError);
        return { ok: false, error: placementError };
      }
      acceptedRegions.push({
        pivotTableId: candidate.pivotTable.id,
        region: candidate.artifacts.region,
      });
    }

    const nextPivotTables: SpreadsheetPivotTable[] = [];
    const nextResultStates = new Map<PivotTableId, PivotTableResultState>();
    for (const candidate of prepared) {
      const source = this.document.pivotSources[candidate.pivotTable.sourceId];
      const nextPivotTable: SpreadsheetPivotTable = {
        ...candidate.pivotTable,
        definition: clonePivotDefinition(candidate.definition),
        resultRevision: candidate.pivotTable.resultRevision + 1,
      };
      nextPivotTables.push(nextPivotTable);
      nextResultStates.set(candidate.pivotTable.id, {
        pivotTableId: candidate.pivotTable.id,
        sourceRevision: source?.revision ?? candidate.sourceCache.sourceRevision,
        resultRevision: nextPivotTable.resultRevision,
        sourceFields: candidate.artifacts.sourceFields,
        sourceMembers: candidate.artifacts.sourceMembers,
        result: candidate.artifacts.result,
        semanticIndex: candidate.artifacts.semanticIndex,
        layout: candidate.artifacts.layout,
        region: candidate.artifacts.region,
      });
    }

    this.host.updateDocument((document) => {
      for (const candidate of prepared) {
        const nextPivotTable = nextPivotTables.find(
          (pivotTable) => pivotTable.id === candidate.pivotTable.id,
        )!;
        const resultState = nextResultStates.get(candidate.pivotTable.id)!;
        document.pivotTables[nextPivotTable.id] = cloneSpreadsheetPivotTable(
          nextPivotTable,
        );
        this.sourceCaches.set(
          candidate.pivotTable.sourceId,
          candidate.sourceCache,
        );
        this.resultStates.set(candidate.pivotTable.id, resultState);
        this.sourceSnapshots.set(
          candidate.pivotTable.id,
          candidate.artifacts.sourceSnapshot,
        );
      }
      for (const pivotTable of nextPivotTables) {
        this.synchronizePivotTableDependents(
          document,
          pivotTable.id,
          nextResultStates.get(pivotTable.id)!,
        );
      }
      commitMutation?.(document);
    }, { reapplyFilters: false });

    return {
      ok: true,
      pivotTables: nextPivotTables.map(cloneSpreadsheetPivotTable),
    };
  }

  private createCompletedDefinitionBatchTask(
    result: PivotTableDefinitionBatchResult,
  ): PivotTableDefinitionBatchTask {
    return {
      cancel(): void {},
      result: Promise.resolve(result),
    };
  }

  updateDefinitionAsync(
    pivotTableIdOrName: string,
    definition: PivotDefinition,
    executor: PivotComputationExecutor,
  ): PivotTableRefreshTask {
    const pivotTable = this.resolve(pivotTableIdOrName);
    if (!pivotTable) {
      return this.createCompletedRefreshTask({
        ok: false,
        error: {
          code: "missingPivotTable",
          message: `PivotTable "${pivotTableIdOrName}" does not exist.`,
        },
      });
    }
    this.cancelAutomaticRefreshTask();
    const task = this.beginExistingPivotComputation(
      pivotTable,
      clonePivotDefinition(definition),
      executor,
    );
    this.host.registerComputationTask([pivotTable.id], task);
    return task;
  }

  move(
    pivotTableIdOrName: string,
    destination: PivotTableDestination,
  ): PivotTableRefreshResult {
    const pivotTable = this.resolve(pivotTableIdOrName);
    if (!pivotTable) {
      return {
        ok: false,
        error: {
          code: "missingPivotTable",
          message: `PivotTable "${pivotTableIdOrName}" does not exist.`,
        },
      };
    }
    const previousResultState = this.resultStates.get(pivotTable.id);
    if (!previousResultState?.result || !previousResultState.layout) {
      return this.failRefresh(pivotTable, {
        code: "invalidDestination",
        message: `PivotTable "${pivotTable.name}" has no valid result to place.`,
        pivotTableId: pivotTable.id,
        sourceId: pivotTable.sourceId,
      });
    }

    const region = createPivotGeneratedRegion(
      destination.sheetId,
      destination.anchor,
      previousResultState.layout,
    );
    const source = this.document.pivotSources[pivotTable.sourceId];
    let sourceCache: PivotSourceCacheState | undefined;
    if (source) {
      try {
        sourceCache = this.resolveSourceCache(source);
        const resolvedSource = sourceCache.resolvedSource;
        const dependencyError = this.preflightDependencyCycle(
          resolvedSource,
          [region],
          {
            pivotTableId: pivotTable.id,
            sourceId: pivotTable.sourceId,
          },
          { excludeActivePivotTableIds: new Set([pivotTable.id]) },
        );
        if (dependencyError) {
          return this.failRefresh(pivotTable, dependencyError);
        }
      } catch (error) {
        if (!(error instanceof PivotSourceResolutionError)) throw error;
        // Moving a retained result remains allowed when its source cannot currently refresh.
      }
    }
    const placementError = this.preflightPlacement(
      pivotTable.id,
      pivotTable.sourceId,
      region,
      { excludePivotTableIds: new Set([pivotTable.id]) },
    );
    if (placementError) {
      return this.failRefresh(pivotTable, placementError);
    }

    const nextPivotTable: SpreadsheetPivotTable = {
      ...pivotTable,
      sheetId: destination.sheetId,
      anchor: { ...destination.anchor },
      definition: clonePivotDefinition(pivotTable.definition),
    };
    const retainedError = previousResultState.lastRefreshError
      && !isPivotPlacementError(previousResultState.lastRefreshError)
      && previousResultState.lastRefreshError.code !== "dependencyCycle"
      ? {
          ...previousResultState.lastRefreshError,
          ...(previousResultState.lastRefreshError.blockingRegion
            ? {
                blockingRegion: clonePivotBlockingRegion(
                  previousResultState.lastRefreshError.blockingRegion,
                ),
              }
            : {}),
        }
      : undefined;
    const nextResultState: PivotTableResultState = {
      ...previousResultState,
      region,
      ...(retainedError ? { lastRefreshError: retainedError } : {}),
    };
    if (!retainedError) delete nextResultState.lastRefreshError;

    this.updatePivotTableTopology((document) => {
      document.pivotTables[pivotTable.id] = cloneSpreadsheetPivotTable(nextPivotTable);
      if (sourceCache) this.sourceCaches.set(pivotTable.sourceId, sourceCache);
      this.resultStates.set(pivotTable.id, nextResultState);
      this.synchronizePivotTableDependents(
        document,
        pivotTable.id,
        nextResultState,
      );
    }, { reapplyFilters: false });

    return {
      ok: true,
      pivotTable: cloneSpreadsheetPivotTable(nextPivotTable),
      resultState: clonePivotTableResultState(nextResultState),
    };
  }

  duplicate(
    pivotTableIdOrName: string,
    destination: PivotTableDestination,
  ): PivotTableRefreshResult {
    const pivotTable = this.resolve(pivotTableIdOrName);
    if (!pivotTable) {
      return {
        ok: false,
        error: {
          code: "missingPivotTable",
          message: `PivotTable "${pivotTableIdOrName}" does not exist.`,
        },
      };
    }
    const previousResultState = this.resultStates.get(pivotTable.id);
    if (!previousResultState?.result || !previousResultState.layout) {
      return {
        ok: false,
        error: {
          code: "invalidDestination",
          message: `PivotTable "${pivotTable.name}" has no valid result to duplicate.`,
          pivotTableId: pivotTable.id,
          sourceId: pivotTable.sourceId,
        },
        pivotTable: cloneSpreadsheetPivotTable(pivotTable),
        ...(previousResultState
          ? { previousResultState: clonePivotTableResultState(previousResultState) }
          : {}),
      };
    }

    const region = createPivotGeneratedRegion(
      destination.sheetId,
      destination.anchor,
      previousResultState.layout,
    );
    const source = this.document.pivotSources[pivotTable.sourceId];
    let sourceCache: PivotSourceCacheState | undefined;
    if (source) {
      try {
        sourceCache = this.resolveSourceCache(source);
        const dependencyError = this.preflightDependencyCycle(
          sourceCache.resolvedSource,
          [region],
          {
            pivotTableId: pivotTable.id,
            sourceId: pivotTable.sourceId,
          },
        );
        if (dependencyError) return { ok: false, error: dependencyError };
      } catch (error) {
        if (!(error instanceof PivotSourceResolutionError)) throw error;
        // A retained report can still be duplicated while its source is unavailable.
      }
    }
    const placementError = this.preflightPlacement(
      undefined,
      pivotTable.sourceId,
      region,
    );
    if (placementError) return { ok: false, error: placementError };

    const pivotTableIdReservation = this.planPivotTableIds(1);
    const conditionalFormatIdReservation = this.host.planConditionalFormatRuleIds(
      countPivotConditionalFormatRules(this.document, pivotTable.id),
    );
    const duplicate = preparePivotTableDuplicate(
      pivotTable,
      previousResultState,
      destination,
      pivotTableIdReservation.ids[0]!,
      this.nextDefaultName(),
    );
    const nextPivotTable = duplicate.pivotTable;
    const nextResultState = duplicate.resultState;
    const sourceSnapshot = this.sourceSnapshots.get(pivotTable.id);
    const conditionalFormatRules = duplicatePivotConditionalFormatRules(
      this.document,
      pivotTable.id,
      nextPivotTable.id,
      nextResultState,
      conditionalFormatIdReservation.ids,
    );

    this.updatePivotTableTopology((document) => {
      document.pivotTables[nextPivotTable.id] = cloneSpreadsheetPivotTable(
        nextPivotTable,
      );
      if (sourceCache) this.sourceCaches.set(pivotTable.sourceId, sourceCache);
      this.resultStates.set(nextPivotTable.id, nextResultState);
      if (sourceSnapshot) {
        this.sourceSnapshots.set(
          nextPivotTable.id,
          clonePivotTableSourceSnapshot(sourceSnapshot),
        );
      }
      const targetSheet = document.sheets[nextPivotTable.sheetId];
      if (targetSheet && conditionalFormatRules.length > 0) {
        setConditionalFormatRules(targetSheet, [
          ...(targetSheet.conditionalFormats ?? []),
          ...conditionalFormatRules,
        ]);
      }
      this.synchronizePivotTableDependents(
        document,
        nextPivotTable.id,
        nextResultState,
      );
      this.commitPivotTableIds(pivotTableIdReservation);
      this.host.commitConditionalFormatRuleIds(conditionalFormatIdReservation);
    }, { reapplyFilters: false });

    return {
      ok: true,
      pivotTable: cloneSpreadsheetPivotTable(nextPivotTable),
      resultState: clonePivotTableResultState(nextResultState),
    };
  }

  rename(pivotTableIdOrName: string, name: string): boolean {
    const pivotTable = this.resolve(pivotTableIdOrName);
    if (!pivotTable) return false;

    const nextName = name.trim();
    if (nextName === pivotTable.name) return false;
    if (this.validateName(nextName, pivotTable.id)) return false;

    this.updatePivotTableTopology((document) => {
      const target = document.pivotTables[pivotTable.id];
      if (target) target.name = nextName;
    }, { recalc: false, reapplyFilters: false });
    return true;
  }

  remove(pivotTableIdOrName: string): boolean {
    const pivotTable = this.resolve(pivotTableIdOrName);
    if (!pivotTable) return false;

    this.updatePivotTableTopology((document) => {
      delete document.pivotTables[pivotTable.id];
      for (const [objectId, object] of Object.entries(document.sheetObjects)) {
        if (
          object.kind === "chart"
          && object.chart?.pivotChart
          && object.chart.source?.kind === "pivotTableResult"
          && object.chart.source.pivotTableId === pivotTable.id
        ) {
          delete document.sheetObjects[objectId];
          continue;
        }
        if (object.kind !== "slicer") continue;
        const pivotTableIds = object.slicer.pivotTableIds.filter(
          (candidate) => candidate !== pivotTable.id,
        );
        if (pivotTableIds.length === object.slicer.pivotTableIds.length) continue;
        if (pivotTableIds.length === 0) {
          delete document.sheetObjects[objectId];
          continue;
        }
        object.slicer = {
          ...object.slicer,
          pivotTableIds,
        };
      }
      this.resultStates.delete(pivotTable.id);
      this.sourceSnapshots.delete(pivotTable.id);
      this.synchronizePivotTableDependents(document, pivotTable.id);
    }, { reapplyFilters: false });
    return true;
  }

  getData(
    pivotTableIdOrName: string,
    query: PivotDataQuery,
  ): PivotDataQueryResult {
    const pivotTable = this.resolve(pivotTableIdOrName);
    if (!pivotTable) {
      return {
        ok: false,
        error: {
          code: "missingPivotTable",
          message: `PivotTable "${pivotTableIdOrName}" does not exist.`,
        },
      };
    }
    const state = this.resultStates.get(pivotTable.id);
    if (!state) {
      return {
        ok: false,
        error: {
          code: "missingResult",
          message: `PivotTable "${pivotTable.name}" does not have a semantic result to query.`,
          pivotTableId: pivotTable.id,
        },
      };
    }
    return resolvePivotDataQuery(state, query, {
      locale: this.host.getLocale(),
      numericBackend: this.host.numericBackend,
    });
  }

  getDataAtCell(
    sheetId: string,
    row: number,
    col: number,
    query: PivotDataQuery,
  ): PivotDataQueryResult {
    const match = this.findGeneratedCell(sheetId, row, col);
    if (!match) {
      return {
        ok: false,
        error: {
          code: "missingPivotTable",
          message: "The reference is not inside a generated PivotTable region.",
        },
      };
    }
    return this.getData(match.pivotTableId, query);
  }

  getConditionalFormatScopeAtCell(
    sheetId: string,
    row: number,
    col: number,
  ): ConditionalFormatPivotScope | null {
    const match = this.findGeneratedCell(sheetId, row, col);
    return match
      ? createPivotConditionalFormatScope(match.pivotTableId, match.cell)
      : null;
  }

  resolveConditionalFormatScope(
    sheetId: string,
    scope: ConditionalFormatPivotScope,
  ): CellRange[] {
    const pivotTable = this.document.pivotTables[scope.pivotTableId];
    if (!pivotTable || pivotTable.sheetId !== sheetId) return [];
    return createPivotConditionalFormatRanges(
      this.resultStates.get(pivotTable.id),
      scope.measureId,
    );
  }

  getDetailsAtCell(
    sheetId: string,
    row: number,
    col: number,
  ): PivotDrillThroughResult {
    return getPivotDetailsAtCell(this.drillThroughContext, sheetId, row, col);
  }

  canShowDetailsAtCell(
    sheetId: string,
    row: number,
    col: number,
  ): boolean {
    return canShowPivotDetailsAtCell(
      this.drillThroughContext,
      sheetId,
      row,
      col,
    );
  }

  findGeneratedCell(
    sheetId: string,
    row: number,
    col: number,
  ): PivotGeneratedCellMatch | null {
    return findPivotGeneratedCell(
      this.document,
      this.resultStates,
      sheetId,
      row,
      col,
    );
  }

  hasGeneratedRegionIntersection(
    sheetId: string,
    bounds: RectBounds,
  ): boolean {
    return hasPivotGeneratedRegionIntersection(
      this.resultStates,
      sheetId,
      bounds,
    );
  }

  rebuildResultStates(): void {
    this.resultStates.clear();
    this.sourceCaches.clear();
    this.sourceSnapshots.clear();
    const sheetOrder = new Map(
      this.document.sheetOrder.map((sheetId, index) => [sheetId, index]),
    );
    const pivotTables = Object.values(this.document.pivotTables)
      .sort((left, right) => (
        (sheetOrder.get(left.sheetId) ?? Number.MAX_SAFE_INTEGER)
          - (sheetOrder.get(right.sheetId) ?? Number.MAX_SAFE_INTEGER)
        || left.anchor.row - right.anchor.row
        || left.anchor.col - right.anchor.col
        || left.id.localeCompare(right.id)
      ));
    const sourceCaches = new Map<PivotSourceId, PivotSourceCacheState>();
    const sourceErrors = new Map<PivotSourceId, unknown>();
    for (const sourceId of new Set(
      pivotTables.map((pivotTable) => pivotTable.sourceId),
    )) {
      const source = this.document.pivotSources[sourceId];
      if (!source) continue;
      try {
        sourceCaches.set(
          sourceId,
          createPivotSourceCacheState(this.resolveSource(source)),
        );
      } catch (error) {
        sourceErrors.set(sourceId, error);
      }
    }
    const candidates = new Map<PivotTableId, {
      pivotTable: SpreadsheetPivotTable;
      source: PivotSource;
      resolvedSource: ResolvedPivotSource;
      artifacts: ComputedPivotArtifacts;
    }>();

    for (const pivotTable of pivotTables) {
      const source = this.document.pivotSources[pivotTable.sourceId];
      if (!source) {
        this.resultStates.set(pivotTable.id, {
          pivotTableId: pivotTable.id,
          sourceRevision: 1,
          resultRevision: pivotTable.resultRevision,
          sourceFields: null,
          sourceMembers: null,
          result: null,
          semanticIndex: null,
          layout: null,
          region: null,
          lastRefreshError: {
            code: "missingSource",
            message: `Pivot source "${pivotTable.sourceId}" does not exist.`,
            pivotTableId: pivotTable.id,
            sourceId: pivotTable.sourceId,
          },
        });
        continue;
      }

      try {
        const sourceError = sourceErrors.get(source.id);
        if (sourceError) throw sourceError;
        const sourceCache = sourceCaches.get(source.id);
        if (!sourceCache) {
          throw new PivotSourceResolutionError(
            "invalidSource",
            `Pivot source "${source.id}" does not have a runtime cache.`,
            source.id,
          );
        }
        const resolvedSource = sourceCache.resolvedSource;
        const artifacts = this.computeArtifacts(
          resolvedSource,
          pivotTable.definition,
          {
            sheetId: pivotTable.sheetId,
            anchor: pivotTable.anchor,
          },
          sourceCache.sourceSnapshot,
        );
        candidates.set(pivotTable.id, {
          pivotTable,
          source,
          resolvedSource,
          artifacts,
        });
      } catch (error) {
        this.resultStates.set(pivotTable.id, {
          pivotTableId: pivotTable.id,
          sourceRevision: source.revision,
          resultRevision: pivotTable.resultRevision,
          sourceFields: null,
          sourceMembers: null,
          result: null,
          semanticIndex: null,
          layout: null,
          region: null,
          lastRefreshError: this.createRefreshError(error, {
            pivotTableId: pivotTable.id,
            sourceId: pivotTable.sourceId,
          }),
        });
      }
    }

    this.sourceCaches = sourceCaches;

    const candidateRegions = Array.from(candidates.values())
      .map((candidate) => candidate.artifacts.region);
    for (const pivotTable of pivotTables) {
      const candidate = candidates.get(pivotTable.id);
      if (!candidate) continue;
      const dependencyError = this.preflightDependencyCycle(
        candidate.resolvedSource,
        candidateRegions,
        {
          pivotTableId: pivotTable.id,
          sourceId: pivotTable.sourceId,
        },
      );
      const placementError = dependencyError
        ?? this.preflightPlacement(
          pivotTable.id,
          pivotTable.sourceId,
          candidate.artifacts.region,
        );
      this.resultStates.set(pivotTable.id, {
        pivotTableId: pivotTable.id,
        sourceRevision: candidate.source.revision,
        resultRevision: pivotTable.resultRevision,
        sourceFields: candidate.artifacts.sourceFields,
        sourceMembers: candidate.artifacts.sourceMembers,
        result: candidate.artifacts.result,
        semanticIndex: candidate.artifacts.semanticIndex,
        layout: candidate.artifacts.layout,
        region: placementError ? null : candidate.artifacts.region,
        ...(placementError ? { lastRefreshError: placementError } : {}),
      });
      this.sourceSnapshots.set(
        pivotTable.id,
        candidate.artifacts.sourceSnapshot,
      );
    }
    for (const pivotTable of pivotTables) {
      this.synchronizePivotTableDependents(
        this.document,
        pivotTable.id,
        this.resultStates.get(pivotTable.id),
      );
    }
  }

  private synchronizePivotTableDependents(
    document: SpreadsheetDocumentState,
    pivotTableId: PivotTableId,
    resultState?: PivotTableResultState,
  ): void {
    this.ensurePivotTableResultFitsSheet(document, resultState?.region);
    synchronizePivotTableResultConsumers(
      document,
      pivotTableId,
      resultState,
      (nextDocument) => this.host.rebuildFormulaPlan(nextDocument),
    );
  }

  private ensurePivotTableResultFitsSheet(
    document: SpreadsheetDocumentState,
    region: PivotGeneratedRegion | null | undefined,
  ): void {
    if (!region) return;

    const targetSheet = document.sheets[region.sheetId];
    if (!targetSheet) return;

    const previousRows = document.config.rows;
    const previousCols = document.config.cols;
    const currentRows = targetSheet.gridRows ?? previousRows;
    const currentCols = targetSheet.gridCols ?? previousCols;
    const requiredRows = region.range.end.row + 1;
    const requiredCols = region.range.end.col + 1;
    if (requiredRows <= currentRows && requiredCols <= currentCols) return;

    for (const sheet of Object.values(document.sheets)) {
      sheet.gridRows ??= previousRows;
      sheet.gridCols ??= previousCols;
    }
    targetSheet.gridRows = Math.max(currentRows, requiredRows);
    targetSheet.gridCols = Math.max(currentCols, requiredCols);
    document.config = {
      rows: Math.max(previousRows, targetSheet.gridRows),
      cols: Math.max(previousCols, targetSheet.gridCols),
    };
  }

  private get drillThroughContext() {
    return {
      document: this.document,
      resultStates: this.resultStates,
      sourceSnapshots: this.sourceSnapshots,
      locale: this.host.getLocale(),
      numericBackend: this.host.numericBackend,
      findGeneratedCell: (sheetId: string, row: number, col: number) => (
        this.findGeneratedCell(sheetId, row, col)
      ),
    };
  }

  private get document(): SpreadsheetDocumentState {
    return this.host.getDocument();
  }

  private resolveSourceCache(source: PivotSource): PivotSourceCacheState {
    const current = this.sourceCaches.get(source.id);
    return current && isPivotSourceCacheCurrent(current, source)
      ? current
      : createPivotSourceCacheState(this.resolveSource(source));
  }

  private getSourceCacheSnapshots(): ReadonlyMap<
    PivotSourceId,
    PivotTableSourceSnapshot
  > {
    return new Map(
      [...this.sourceCaches].map(([sourceId, cache]) => [
        sourceId,
        cache.sourceSnapshot,
      ]),
    );
  }

  private nextId(): string {
    const reservation = this.planPivotTableIds(1);
    this.commitPivotTableIds(reservation);
    return reservation.ids[0]!;
  }

  private getSynchronizedCounter(): number {
    let counter = this.counter;
    for (const pivotTable of Object.values(this.document.pivotTables)) {
      const ordinal = getGeneratedIdOrdinal(pivotTable.id, "pivot-table-");
      if (ordinal !== null) counter = Math.max(counter, ordinal);
    }
    return counter;
  }

  private nextDefaultName(): string {
    let index = 1;
    while (this.validateName(`PivotTable${index}`)) {
      index += 1;
    }
    return `PivotTable${index}`;
  }

  private resolve(
    pivotTableIdOrName: string,
  ): SpreadsheetPivotTable | undefined {
    const byId = this.document.pivotTables[pivotTableIdOrName];
    if (byId) return byId;
    const nameKey = pivotTableIdOrName.trim().toUpperCase();
    return Object.values(this.document.pivotTables).find(
      (pivotTable) => pivotTable.name.toUpperCase() === nameKey,
    );
  }

  private validateName(
    name: string,
    excludePivotTableId?: PivotTableId,
  ): PivotRefreshError | null {
    if (name.trim().length === 0) {
      return {
        code: "invalidName",
        message: "PivotTable names cannot be empty.",
      };
    }
    const nameKey = name.trim().toUpperCase();
    const conflict = Object.values(this.document.pivotTables).find(
      (pivotTable) => (
        pivotTable.id !== excludePivotTableId
        && pivotTable.name.toUpperCase() === nameKey
      ),
    );
    return conflict
      ? {
          code: "nameConflict",
          message: `PivotTable name "${name.trim()}" is already in use.`,
          pivotTableId: conflict.id,
        }
      : null;
  }

  private commitResult(
    pivotTable: SpreadsheetPivotTable,
    definition: PivotDefinition,
    artifacts: ComputedPivotArtifacts,
    sourceCache: PivotSourceCacheState,
    commitMutation?: (document: SpreadsheetDocumentState) => void,
  ): PivotTableRefreshResult {
    const source = this.document.pivotSources[pivotTable.sourceId];
    const sourceRevision = source?.revision ?? sourceCache.sourceRevision;
    const nextPivotTable: SpreadsheetPivotTable = {
      ...pivotTable,
      definition: clonePivotDefinition(definition),
      resultRevision: pivotTable.resultRevision + 1,
    };
    const resultState: PivotTableResultState = {
      pivotTableId: pivotTable.id,
      sourceRevision,
      resultRevision: nextPivotTable.resultRevision,
      sourceFields: artifacts.sourceFields,
      sourceMembers: artifacts.sourceMembers,
      result: artifacts.result,
      semanticIndex: artifacts.semanticIndex,
      layout: artifacts.layout,
      region: artifacts.region,
    };

    this.host.updateDocument((document) => {
      document.pivotTables[pivotTable.id] = cloneSpreadsheetPivotTable(nextPivotTable);
      this.sourceCaches.set(pivotTable.sourceId, sourceCache);
      this.resultStates.set(pivotTable.id, resultState);
      this.sourceSnapshots.set(pivotTable.id, artifacts.sourceSnapshot);
      this.synchronizePivotTableDependents(
        document,
        pivotTable.id,
        resultState,
      );
      commitMutation?.(document);
    }, { reapplyFilters: false });

    return {
      ok: true,
      pivotTable: cloneSpreadsheetPivotTable(nextPivotTable),
      resultState: clonePivotTableResultState(resultState),
    };
  }

  private beginExistingPivotComputation(
    pivotTable: SpreadsheetPivotTable,
    definition: PivotDefinition,
    executor: PivotComputationExecutor,
  ): PivotTableRefreshTask {
    const source = this.document.pivotSources[pivotTable.sourceId];
    if (!source) {
      return this.createCompletedRefreshTask(this.failRefresh(pivotTable, {
        code: "missingSource",
        message: `Pivot source "${pivotTable.sourceId}" does not exist.`,
        pivotTableId: pivotTable.id,
        sourceId: pivotTable.sourceId,
      }));
    }

    let sourceCache: PivotSourceCacheState;
    let resolvedSource: ResolvedPivotSource;
    let prepared: PreparedPivotArtifactComputation;
    try {
      sourceCache = this.resolveSourceCache(source);
      resolvedSource = sourceCache.resolvedSource;
      prepared = this.prepareArtifactComputation(
        resolvedSource,
        definition,
        {
          sheetId: pivotTable.sheetId,
          anchor: pivotTable.anchor,
        },
        sourceCache.sourceSnapshot,
      );
    } catch (error) {
      return this.createCompletedRefreshTask(this.failRefresh(
        pivotTable,
        this.createRefreshError(error, {
          pivotTableId: pivotTable.id,
          sourceId: pivotTable.sourceId,
        }),
      ));
    }

    const documentRevision = this.host.getDocumentRevision();
    const localeDependencySnapshot = this.host.getLocale();
    const pivotTableDependencySnapshot = cloneSpreadsheetPivotTable(pivotTable);
    const sourceDependencySnapshot = clonePivotSource(source);
    let execution: ReturnType<PivotComputationExecutor["execute"]>;
    try {
      execution = executor.execute(prepared.input);
    } catch (error) {
      return this.createCompletedRefreshTask(this.failRefresh(
        pivotTable,
        this.createExecutionRefreshError(error, {
          pivotTableId: pivotTable.id,
          sourceId: pivotTable.sourceId,
        }),
      ));
    }
    let canceled = false;
    const result = execution.result
      .then((computedResult): PivotTableRefreshResult => {
        if (canceled) {
          return this.createUncommittedRefreshFailure(pivotTable, {
            code: "computationCanceled",
            message: "PivotTable computation was canceled.",
            pivotTableId: pivotTable.id,
            sourceId: pivotTable.sourceId,
          });
        }
        if (
          this.host.getLocale() !== localeDependencySnapshot
          || (
            this.host.getDocumentRevision() !== documentRevision
            && !this.isComputationDependencySnapshotCurrent(
              pivotTableDependencySnapshot,
              sourceDependencySnapshot,
            )
          )
        ) {
          return this.createUncommittedRefreshFailure(pivotTable, {
            code: "staleComputation",
            message: "PivotTable computation became stale before commit.",
            pivotTableId: pivotTable.id,
            sourceId: pivotTable.sourceId,
          });
        }

        const artifacts = this.completeArtifactComputation(
          prepared,
          computedResult,
        );
        const dependencyError = this.preflightDependencyCycle(
          resolvedSource,
          [
            artifacts.region,
            this.resultStates.get(pivotTable.id)?.region ?? null,
          ],
          {
            pivotTableId: pivotTable.id,
            sourceId: pivotTable.sourceId,
          },
        );
        if (dependencyError) {
          return this.failRefresh(pivotTable, dependencyError);
        }
        const placementError = this.preflightPlacement(
          pivotTable.id,
          pivotTable.sourceId,
          artifacts.region,
          { excludePivotTableIds: new Set([pivotTable.id]) },
        );
        if (placementError) {
          return this.failRefresh(pivotTable, placementError);
        }
        return this.commitResult(
          pivotTable,
          definition,
          artifacts,
          sourceCache,
        );
      })
      .catch((error): PivotTableRefreshResult => {
        if (canceled || error instanceof PivotComputationCanceledError) {
          return this.createUncommittedRefreshFailure(pivotTable, {
            code: "computationCanceled",
            message: "PivotTable computation was canceled.",
            pivotTableId: pivotTable.id,
            sourceId: pivotTable.sourceId,
          });
        }
        return this.failRefresh(
          pivotTable,
          this.createExecutionRefreshError(error, {
            pivotTableId: pivotTable.id,
            sourceId: pivotTable.sourceId,
          }),
        );
      });

    return {
      cancel(): void {
        canceled = true;
        execution.cancel();
      },
      result,
    };
  }

  private createCompletedRefreshTask(
    result: PivotTableRefreshResult,
  ): PivotTableRefreshTask {
    return {
      cancel(): void {},
      result: Promise.resolve(result),
    };
  }

  private isComputationDependencySnapshotCurrent(
    pivotTable: SpreadsheetPivotTable,
    source: PivotSource,
  ): boolean {
    const currentPivotTable = this.document.pivotTables[pivotTable.id];
    const currentSource = this.document.pivotSources[source.id];
    if (
      !currentPivotTable
      || !currentSource
      || JSON.stringify(currentPivotTable) !== JSON.stringify(pivotTable)
      || !haveSamePivotSourceDependencies(currentSource, source)
    ) {
      return false;
    }
    return true;
  }

  private createUncommittedRefreshFailure(
    pivotTable: SpreadsheetPivotTable,
    error: PivotRefreshError,
  ): PivotTableRefreshResult {
    const previousResultState = this.resultStates.get(pivotTable.id);
    return {
      ok: false,
      error: { ...error },
      pivotTable: cloneSpreadsheetPivotTable(pivotTable),
      ...(previousResultState
        ? { previousResultState: clonePivotTableResultState(previousResultState) }
        : {}),
    };
  }

  private failRefresh(
    pivotTable: SpreadsheetPivotTable,
    error: PivotRefreshError,
  ): PivotTableRefreshResult {
    this.recordRefreshErrors([pivotTable.id], error);
    const previousResultState = this.resultStates.get(pivotTable.id);
    return {
      ok: false,
      error: {
        ...error,
        ...(error.blockingRegion
          ? { blockingRegion: clonePivotBlockingRegion(error.blockingRegion) }
          : {}),
      },
      pivotTable: cloneSpreadsheetPivotTable(pivotTable),
      ...(previousResultState
        ? { previousResultState: clonePivotTableResultState(previousResultState) }
        : {}),
    };
  }

  private recordRefreshErrors(
    pivotTableIds: readonly PivotTableId[],
    error: PivotRefreshError,
  ): void {
    if (recordPivotRefreshErrors(
      this.document,
      this.resultStates,
      pivotTableIds,
      error,
    )) {
      this.host.notifyRuntimeChange();
    }
  }

  private createRefreshError(
    error: unknown,
    context: {
      pivotTableId?: PivotTableId;
      sourceId?: PivotSourceId;
    },
  ): PivotRefreshError {
    return createPivotRefreshError(error, context);
  }

  private createExecutionRefreshError(
    error: unknown,
    context: {
      pivotTableId?: PivotTableId;
      sourceId?: PivotSourceId;
    },
  ): PivotRefreshError {
    return createPivotExecutionRefreshError(error, context);
  }

  private computeArtifacts(
    resolvedSource: ResolvedPivotSource,
    definition: PivotDefinition,
    destination: PivotTableDestination,
    sourceSnapshot?: PivotTableSourceSnapshot,
  ): ComputedPivotArtifacts {
    return computePivotArtifacts(
      resolvedSource,
      definition,
      destination,
      this.artifactBuilderOptions,
      sourceSnapshot,
    );
  }

  private prepareArtifactComputation(
    resolvedSource: ResolvedPivotSource,
    definition: PivotDefinition,
    destination: PivotTableDestination,
    sourceSnapshot = createPivotTableSourceSnapshot(resolvedSource),
  ): PreparedPivotArtifactComputation {
    return preparePivotArtifactComputation(
      resolvedSource,
      definition,
      destination,
      this.artifactBuilderOptions,
      sourceSnapshot,
    );
  }

  private completeArtifactComputation(
    prepared: PreparedPivotArtifactComputation,
    computed: PivotComputationOutput,
  ): ComputedPivotArtifacts {
    return completePivotArtifactComputation(
      prepared,
      computed,
      this.host.numericBackend,
    );
  }

  private get artifactBuilderOptions() {
    return {
      locale: this.host.getLocale(),
      numericBackend: this.host.numericBackend,
    };
  }

  private preflightDependencyCycle(
    resolvedSource: ResolvedPivotSource,
    regions: readonly (PivotGeneratedRegion | null)[],
    context: {
      pivotTableId?: PivotTableId;
      sourceId: PivotSourceId;
    },
    options: PivotDependencyPreflightOptions = {},
  ): PivotRefreshError | null {
    return preflightPivotDependencyCycle({
      resolvedSource,
      regions,
      context,
      resultStates: this.resultStates,
      formulaGraph: this.host.getFormulaGraph(),
      options,
    });
  }

  private preflightPlacement(
    pivotTableId: PivotTableId | undefined,
    sourceId: PivotSourceId,
    region: PivotGeneratedRegion,
    options: PivotPlacementPreflightOptions = {},
  ): PivotRefreshError | null {
    return preflightPivotPlacement({
      document: this.document,
      resultStates: this.resultStates,
      pivotTableId,
      sourceId,
      region,
      options,
    });
  }
}
