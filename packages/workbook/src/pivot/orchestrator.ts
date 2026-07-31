import {
  doBoundsIntersect,
  normalizeBounds,
  type RectBounds,
} from "@msheet/core/bounds";
import type { NumericBackend } from "@msheet/core/numeric";
import type {
  CellRange,
  ConditionalFormatPivotScope,
  ConditionalFormatRule,
} from "@msheet/core/types";
import { getSpreadsheetTableBounds } from "@msheet/core/tables";
import { cloneConditionalFormatRule } from "@msheet/conditional-formatting";
import type { SpreadsheetDocumentState } from "../document-state";
import {
  clonePivotBlockingRegion,
  clonePivotCellValue,
  clonePivotDefinition,
  clonePivotGeneratedRegion,
  clonePivotSource,
  clonePivotSources,
  clonePivotTabularLayoutCell,
  clonePivotTableResultState,
  canResolvePivotDrillThrough,
  createPivotTableResultWindow,
  cloneSpreadsheetPivotTable,
  cloneSpreadsheetPivotTables,
  computePivotOutput,
  computePivotTabularLayout,
  createPivotGeneratedRegion,
  createPivotSemanticLookupIndex,
  normalizePivotStyleOptions,
  resolvePivotDataQuery,
  resolvePivotDrillThrough,
  PivotComputationError,
  PivotComputationCanceledError,
  PivotSourceResolutionError,
  type CreatePivotTableInput,
  type ComputePivotResultInput,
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
  type PivotSourceMember,
  type PivotSourceId,
  type PivotSourceUpdateResult,
  type PivotStyleOptions,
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
  type PivotTabularLayoutCell,
  type ResolvedPivotSource,
  type SpreadsheetPivotTable,
} from "./index";
import {
  preflightPivotDependencyCycle,
  type PivotDependencyPreflightOptions,
} from "./dependency-cycle";
import {
  isPivotPlacementError,
  preflightPivotPlacement,
  type PivotPlacementPreflightOptions,
} from "./placement";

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
  nextConditionalFormatRuleId(): string;
  notifyRuntimeChange(): void;
  rebuildFormulaPlan(document: SpreadsheetDocumentState): void;
  numericBackend: NumericBackend;
}

export interface PivotGeneratedCellMatch {
  pivotTableId: PivotTableId;
  cell: PivotTabularLayoutCell;
  headerRowCount: number;
  region: PivotGeneratedRegion;
  rowHeaderColumnCount: number;
  style: PivotStyleOptions;
}

interface ComputedPivotArtifacts {
  sourceFields: ResolvedPivotSource["fields"];
  sourceSnapshot: PivotTableSourceSnapshot;
  sourceMembers: readonly PivotSourceMember[];
  result: PivotComputationOutput["result"];
  semanticIndex: PivotTableResultState["semanticIndex"];
  layout: ReturnType<typeof computePivotTabularLayout>;
  region: PivotGeneratedRegion;
}

interface PreparedPivotArtifactComputation {
  destination: PivotTableDestination;
  input: ComputePivotResultInput;
  sourceFields: ResolvedPivotSource["fields"];
  sourceSnapshot: PivotTableSourceSnapshot;
}

export interface PivotSourceDirtiness {
  all?: boolean;
  cellKeys?: ReadonlySet<string>;
  ranges?: readonly {
    sheetId: string;
    range: CellRange;
  }[];
  tableIds?: ReadonlySet<string>;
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
  pivotTables: SpreadsheetPivotTable[];
  computations: PreparedPivotRefreshComputation[];
  resolvedSources: Map<PivotSourceId, ResolvedPivotSource>;
}

export class PivotTableOrchestrator {
  private counter = 0;
  private resultStates = new Map<PivotTableId, PivotTableResultState>();
  private sourceSnapshots = new Map<PivotTableId, PivotTableSourceSnapshot>();
  private automaticRefreshTask: PivotTableRefreshAllTask | null = null;

  constructor(private readonly host: PivotTableOrchestratorHost) {}

  syncCounter(): void {
    let maxId = 0;
    for (const pivotTable of Object.values(this.document.pivotTables)) {
      const match = pivotTable.id.match(/^pivot-table-(\d+)$/);
      if (!match) continue;
      maxId = Math.max(maxId, Number.parseInt(match[1]!, 10));
    }
    this.counter = Math.max(this.counter, maxId);
  }

  resolveSource(source: PivotSource): ResolvedPivotSource {
    return this.host.resolveSource(source);
  }

  addSource(source: PivotSource): PivotSource | null {
    if (this.document.pivotSources[source.id]) return null;

    const nextSource = clonePivotSource(source);
    this.resolveSource(nextSource);
    this.host.updateDocument((document) => {
      document.pivotSources[nextSource.id] = clonePivotSource(nextSource);
    }, { recalc: false, reapplyFilters: false });

    return clonePivotSource(nextSource);
  }

  getSource(sourceId: PivotSourceId): PivotSource | undefined {
    const source = this.document.pivotSources[sourceId];
    return source ? clonePivotSource(source) : undefined;
  }

  getSources(): Record<PivotSourceId, PivotSource> {
    return clonePivotSources(this.document.pivotSources);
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
    this.automaticRefreshTask?.cancel();
    this.automaticRefreshTask = null;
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
    return this.beginDeferredRefreshSourcesComputation(
      new Set(pivotTables.map((pivotTable) => pivotTable.sourceId)),
      false,
      executor,
    );
  }

  refreshAutomaticSources(): PivotTableRefreshAllResult {
    const sourceIds = new Set<PivotSourceId>();
    const pivotTables = this.getRefreshOrderedPivotTables();
    for (const source of Object.values(this.document.pivotSources)) {
      if (source.refreshPolicy !== "onSourceChange") continue;
      const dependentPivotTables = pivotTables.filter(
        (candidate) => candidate.sourceId === source.id,
      );
      if (dependentPivotTables.length === 0) continue;
      try {
        const currentSnapshot = createPivotTableSourceSnapshot(
          this.resolveSource(source),
        );
        if (dependentPivotTables.some((pivotTable) => {
          const previousSnapshot = this.sourceSnapshots.get(pivotTable.id);
          const resultState = this.resultStates.get(pivotTable.id);
          return !previousSnapshot
            || resultState?.sourceRevision !== source.revision
            || !haveSamePivotTableSourceSnapshot(
              currentSnapshot,
              previousSnapshot,
            );
        })) {
          sourceIds.add(source.id);
        }
      } catch {
        sourceIds.add(source.id);
      }
    }
    return this.refreshSources(sourceIds);
  }

  refreshAutomaticSourcesAsync(
    dirtiness: PivotSourceDirtiness,
    executor: PivotComputationExecutor,
  ): PivotTableRefreshAllTask {
    const sourceIds = new Set(
      Object.values(this.document.pivotSources)
        .filter((source) => (
          source.refreshPolicy === "onSourceChange"
          && this.sourceDependsOnDirtiness(source, dirtiness)
        ))
        .map((source) => source.id),
    );
    if (sourceIds.size === 0) {
      return this.createCompletedRefreshAllTask({
        ok: true,
        sources: [],
        pivotTables: [],
      });
    }

    this.automaticRefreshTask?.cancel();
    const task = this.beginDeferredRefreshSourcesComputation(
      sourceIds,
      true,
      executor,
    );
    this.automaticRefreshTask = task;
    void task.result.then(() => {
      if (this.automaticRefreshTask === task) {
        this.automaticRefreshTask = null;
      }
    });
    return task;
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
    const result = Promise.all(executions.map((execution) => execution.result))
      .then((outputs): PivotTableRefreshAllResult => {
        if (canceled) return this.createCanceledRefreshAllResult();
        return this.completeRefreshSourcesComputation(batch, outputs);
      })
      .catch((error): PivotTableRefreshAllResult => {
        if (canceled || error instanceof PivotComputationCanceledError) {
          return this.createCanceledRefreshAllResult();
        }
        for (const execution of executions) execution.cancel();
        const computation = batch.computations[0];
        const refreshError = this.createExecutionRefreshError(error, {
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
    const allPivotTables = this.getRefreshOrderedPivotTables();
    const nextSources = new Map<PivotSourceId, PivotSource>();
    const resolvedSources = new Map<PivotSourceId, ResolvedPivotSource>();

    for (const sourceId of [...sourceIds].sort()) {
      const source = this.document.pivotSources[sourceId];
      if (!source) continue;
      const dependentPivotTables = allPivotTables.filter(
        (pivotTable) => pivotTable.sourceId === sourceId,
      );
      if (dependentPivotTables.length === 0) continue;
      const nextSource = {
        ...clonePivotSource(source),
        revision: source.revision + 1,
      };
      let resolvedSource: ResolvedPivotSource;
      try {
        resolvedSource = this.resolveSource(nextSource);
      } catch (error) {
        const refreshError = this.createRefreshError(error, { sourceId });
        this.recordRefreshErrors(
          dependentPivotTables.map((pivotTable) => pivotTable.id),
          refreshError,
        );
        return { result: { ok: false, error: refreshError } };
      }

      if (skipUnchangedSources) {
        const currentSnapshot = createPivotTableSourceSnapshot(resolvedSource);
        const changed = dependentPivotTables.some((pivotTable) => {
          const previousSnapshot = this.sourceSnapshots.get(pivotTable.id);
          const resultState = this.resultStates.get(pivotTable.id);
          return !previousSnapshot
            || resultState?.sourceRevision !== source.revision
            || !haveSamePivotTableSourceSnapshot(
              currentSnapshot,
              previousSnapshot,
            );
        });
        if (!changed) continue;
      }

      nextSources.set(sourceId, nextSource);
      resolvedSources.set(sourceId, resolvedSource);
    }

    const pivotTables = allPivotTables.filter(
      (pivotTable) => nextSources.has(pivotTable.sourceId),
    );
    const sourceSnapshots = new Map(
      [...resolvedSources].map(([sourceId, resolvedSource]) => [
        sourceId,
        createPivotTableSourceSnapshot(resolvedSource),
      ]),
    );
    const computations = pivotTables.map((pivotTable) => {
      const resolvedSource = resolvedSources.get(pivotTable.sourceId)!;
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
          sourceSnapshots.get(pivotTable.sourceId),
        ),
      };
    });
    return {
      batch: {
        documentRevision: this.host.getDocumentRevision(),
        locale: this.host.getLocale(),
        nextSources,
        pivotTables: pivotTables.map(cloneSpreadsheetPivotTable),
        computations,
        resolvedSources,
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

  private sourceDependsOnDirtiness(
    source: PivotSource,
    dirtiness: PivotSourceDirtiness,
  ): boolean {
    if (dirtiness.all) return true;
    if (source.kind === "table" && dirtiness.tableIds?.has(source.tableId)) {
      return true;
    }

    const dependency = source.kind === "range"
      ? {
          sheetId: source.sheetId,
          bounds: normalizeBounds(source.range),
        }
      : (() => {
          const table = this.document.tables[source.tableId];
          return table
            ? {
                sheetId: table.sheetId,
                bounds: getSpreadsheetTableBounds(table),
              }
            : null;
        })();
    if (!dependency) return false;

    for (const dirtyRange of dirtiness.ranges ?? []) {
      if (
        dirtyRange.sheetId === dependency.sheetId
        && doBoundsIntersect(
          dependency.bounds,
          normalizeBounds(dirtyRange.range),
        )
      ) {
        return true;
      }
    }
    const prefix = `${dependency.sheetId}!`;
    for (const key of dirtiness.cellKeys ?? []) {
      if (!key.startsWith(prefix)) continue;
      const [rowText, colText] = key.slice(prefix.length).split(",");
      const row = Number(rowText);
      const col = Number(colText);
      if (
        Number.isInteger(row)
        && Number.isInteger(col)
        && row >= dependency.bounds.topLeft.row
        && row <= dependency.bounds.bottomRight.row
        && col >= dependency.bounds.topLeft.col
        && col <= dependency.bounds.bottomRight.col
      ) {
        return true;
      }
    }
    return false;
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
    const resolvedSources = new Map<PivotSourceId, ResolvedPivotSource>();
    for (const sourceId of [...sourceIds].sort()) {
      const source = this.document.pivotSources[sourceId];
      if (!source) continue;
      const nextSource = {
        ...clonePivotSource(source),
        revision: source.revision + 1,
      };
      try {
        resolvedSources.set(sourceId, this.resolveSource(nextSource));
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
    const sheetOrder = new Map(
      this.document.sheetOrder.map((sheetId, index) => [sheetId, index]),
    );
    return Object.values(this.document.pivotTables).sort((left, right) => (
      (sheetOrder.get(left.sheetId) ?? Number.MAX_SAFE_INTEGER)
        - (sheetOrder.get(right.sheetId) ?? Number.MAX_SAFE_INTEGER)
      || left.anchor.row - right.anchor.row
      || left.anchor.col - right.anchor.col
      || left.id.localeCompare(right.id)
    ));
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
    try {
      const resolvedSource = this.resolveSource(source);
      artifacts = this.computeArtifacts(resolvedSource, definition, {
        sheetId: input.sheetId,
        anchor: input.anchor,
      });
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
    this.host.updateDocument((document) => {
      document.pivotTables[pivotTable.id] = cloneSpreadsheetPivotTable(pivotTable);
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
    const source = this.document.pivotSources[pivotTable.sourceId];
    if (!source) {
      return this.failRefresh(pivotTable, {
        code: "missingSource",
        message: `Pivot source "${pivotTable.sourceId}" does not exist.`,
        pivotTableId: pivotTable.id,
        sourceId: pivotTable.sourceId,
      });
    }

    try {
      const resolvedSource = this.resolveSource(source);
      const artifacts = this.computeArtifacts(
        resolvedSource,
        pivotTable.definition,
        {
          sheetId: pivotTable.sheetId,
          anchor: pivotTable.anchor,
        },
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
        pivotTable.definition,
        artifacts,
        true,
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
    return this.beginExistingPivotComputation(
      pivotTable,
      pivotTable.definition,
      true,
      executor,
    );
  }

  updateDefinition(
    pivotTableIdOrName: string,
    definition: PivotDefinition,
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
      const resolvedSource = this.resolveSource(source);
      const artifacts = this.computeArtifacts(
        resolvedSource,
        nextDefinition,
        {
          sheetId: pivotTable.sheetId,
          anchor: pivotTable.anchor,
        },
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
        false,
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
    return this.beginExistingPivotComputation(
      pivotTable,
      clonePivotDefinition(definition),
      false,
      executor,
    );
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
    if (source) {
      try {
        const resolvedSource = this.resolveSource(source);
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

    this.host.updateDocument((document) => {
      document.pivotTables[pivotTable.id] = cloneSpreadsheetPivotTable(nextPivotTable);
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
    if (source) {
      try {
        const dependencyError = this.preflightDependencyCycle(
          this.resolveSource(source),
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

    const nextPivotTableId = this.nextId();
    const nextPivotTable: SpreadsheetPivotTable = {
      id: nextPivotTableId,
      name: this.nextDefaultName(),
      sourceId: pivotTable.sourceId,
      sheetId: destination.sheetId,
      anchor: { ...destination.anchor },
      definition: clonePivotDefinitionForDuplicate(
        pivotTable.definition,
        nextPivotTableId,
      ),
      resultRevision: 1,
    };
    const retainedError = previousResultState.lastRefreshError
      && !isPivotPlacementError(previousResultState.lastRefreshError)
      && previousResultState.lastRefreshError.code !== "dependencyCycle"
      ? {
          ...previousResultState.lastRefreshError,
          pivotTableId: nextPivotTable.id,
        }
      : undefined;
    const nextResultState = clonePivotTableResultState({
      ...previousResultState,
      pivotTableId: nextPivotTable.id,
      resultRevision: nextPivotTable.resultRevision,
      region,
      ...(retainedError ? { lastRefreshError: retainedError } : {}),
    });
    if (!retainedError) delete nextResultState.lastRefreshError;
    const sourceSnapshot = this.sourceSnapshots.get(pivotTable.id);
    const conditionalFormatRules = Object.values(this.document.sheets)
      .flatMap((sheet) => sheet.conditionalFormats ?? [])
      .filter((rule) => rule.scope?.pivotTableId === pivotTable.id)
      .map((rule) => {
        const duplicateRule = cloneConditionalFormatRule(rule);
        duplicateRule.id = this.host.nextConditionalFormatRuleId();
        duplicateRule.scope = {
          kind: "pivotTableValues",
          pivotTableId: nextPivotTable.id,
          measureId: rule.scope!.measureId,
        };
        duplicateRule.ranges = createPivotConditionalFormatRanges(
          nextResultState,
          duplicateRule.scope.measureId,
        );
        return duplicateRule;
      });

    this.host.updateDocument((document) => {
      document.pivotTables[nextPivotTable.id] = cloneSpreadsheetPivotTable(
        nextPivotTable,
      );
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

    this.host.updateDocument((document) => {
      const target = document.pivotTables[pivotTable.id];
      if (target) target.name = nextName;
    }, { recalc: false, reapplyFilters: false });
    return true;
  }

  remove(pivotTableIdOrName: string): boolean {
    const pivotTable = this.resolve(pivotTableIdOrName);
    if (!pivotTable) return false;

    this.host.updateDocument((document) => {
      delete document.pivotTables[pivotTable.id];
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
    const measureId = match?.cell.coordinates?.measureId;
    return match && measureId
      ? {
          kind: "pivotTableValues",
          pivotTableId: match.pivotTableId,
          measureId,
        }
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
    const match = this.findGeneratedCell(sheetId, row, col);
    if (!match) {
      return {
        ok: false,
        error: {
          code: "missingPivotTable",
          message: "The selected cell is not inside a generated PivotTable region.",
        },
      };
    }
    const pivotTable = this.document.pivotTables[match.pivotTableId];
    if (!pivotTable) {
      return {
        ok: false,
        error: {
          code: "missingPivotTable",
          message: `PivotTable "${match.pivotTableId}" does not exist.`,
          pivotTableId: match.pivotTableId,
        },
      };
    }
    return resolvePivotDrillThrough(
      pivotTable,
      this.resultStates.get(pivotTable.id),
      this.sourceSnapshots.get(pivotTable.id),
      match.cell,
      {
        locale: this.host.getLocale(),
        numericBackend: this.host.numericBackend,
      },
    );
  }

  canShowDetailsAtCell(
    sheetId: string,
    row: number,
    col: number,
  ): boolean {
    const match = this.findGeneratedCell(sheetId, row, col);
    if (!match || !this.document.pivotTables[match.pivotTableId]) return false;
    return canResolvePivotDrillThrough(
      this.resultStates.get(match.pivotTableId),
      this.sourceSnapshots.get(match.pivotTableId),
      match.cell,
      this.host.numericBackend,
    );
  }

  findGeneratedCell(
    sheetId: string,
    row: number,
    col: number,
  ): PivotGeneratedCellMatch | null {
    for (const [pivotTableId, resultState] of this.resultStates) {
      const { layout, region } = resultState;
      if (!layout || !region || region.sheetId !== sheetId) continue;
      if (
        row < region.range.start.row
        || row > region.range.end.row
        || col < region.range.start.col
        || col > region.range.end.col
      ) {
        continue;
      }

      const rowOffset = row - region.anchor.row;
      const colOffset = col - region.anchor.col;
      const cell = layout.cells[rowOffset * layout.width + colOffset];
      if (!cell) continue;
      const pivotTable = this.document.pivotTables[pivotTableId];
      if (!pivotTable) continue;
      return {
        pivotTableId,
        cell: clonePivotTabularLayoutCell(cell),
        headerRowCount: layout.headerRowCount,
        region: clonePivotGeneratedRegion(region),
        rowHeaderColumnCount: layout.rowHeaderColumnCount,
        style: normalizePivotStyleOptions(pivotTable.definition.style),
      };
    }
    return null;
  }

  hasGeneratedRegionIntersection(
    sheetId: string,
    bounds: RectBounds,
  ): boolean {
    const normalized = normalizeBounds(bounds);
    for (const resultState of this.resultStates.values()) {
      const region = resultState.region;
      if (!region || region.sheetId !== sheetId) continue;
      if (doBoundsIntersect(
        normalized,
        normalizeBounds(region.range),
      )) {
        return true;
      }
    }
    return false;
  }

  rebuildResultStates(): void {
    this.resultStates.clear();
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
        const resolvedSource = this.resolveSource(source);
        const artifacts = this.computeArtifacts(
          resolvedSource,
          pivotTable.definition,
          {
            sheetId: pivotTable.sheetId,
            anchor: pivotTable.anchor,
          },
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
    const pivotTable = document.pivotTables[pivotTableId];
    const targetSheet = pivotTable
      ? document.sheets[pivotTable.sheetId]
      : undefined;
    const movedRules: ConditionalFormatRule[] = [];

    for (const sheet of Object.values(document.sheets)) {
      const nextRules: ConditionalFormatRule[] = [];
      for (const rule of sheet.conditionalFormats ?? []) {
        if (rule.scope?.pivotTableId !== pivotTableId) {
          nextRules.push(rule);
          continue;
        }
        if (!targetSheet) continue;
        const nextRule = {
          ...rule,
          ranges: createPivotConditionalFormatRanges(
            resultState,
            rule.scope.measureId,
          ),
        };
        if (sheet.id === targetSheet.id) {
          nextRules.push(nextRule);
        } else {
          movedRules.push(nextRule);
        }
      }
      setConditionalFormatRules(sheet, nextRules);
    }

    if (targetSheet && movedRules.length > 0) {
      setConditionalFormatRules(targetSheet, [
        ...(targetSheet.conditionalFormats ?? []),
        ...movedRules,
      ]);
    }

    let namedRangesChanged = false;
    for (const [key, namedRange] of Object.entries(document.namedRanges)) {
      if (namedRange.source?.pivotTableId !== pivotTableId) continue;
      if (!pivotTable) {
        delete document.namedRanges[key];
        namedRangesChanged = true;
        continue;
      }
      const region = resultState?.region;
      if (!region) continue;
      if (
        namedRange.sheetId === region.sheetId
        && namedRange.start.row === region.range.start.row
        && namedRange.start.col === region.range.start.col
        && namedRange.end.row === region.range.end.row
        && namedRange.end.col === region.range.end.col
      ) {
        continue;
      }
      document.namedRanges[key] = {
        ...namedRange,
        sheetId: region.sheetId,
        start: { ...region.range.start },
        end: { ...region.range.end },
        source: { ...namedRange.source },
      };
      namedRangesChanged = true;
    }
    if (namedRangesChanged) this.host.rebuildFormulaPlan(document);
  }

  private get document(): SpreadsheetDocumentState {
    return this.host.getDocument();
  }

  private nextId(): string {
    return `pivot-table-${++this.counter}`;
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
    advanceSourceRevision: boolean,
  ): PivotTableRefreshResult {
    const source = this.document.pivotSources[pivotTable.sourceId];
    const nextSourceRevision = source
      ? source.revision + (advanceSourceRevision ? 1 : 0)
      : 1;
    const nextPivotTable: SpreadsheetPivotTable = {
      ...pivotTable,
      definition: clonePivotDefinition(definition),
      resultRevision: pivotTable.resultRevision + 1,
    };
    const resultState: PivotTableResultState = {
      pivotTableId: pivotTable.id,
      sourceRevision: nextSourceRevision,
      resultRevision: nextPivotTable.resultRevision,
      sourceFields: artifacts.sourceFields,
      sourceMembers: artifacts.sourceMembers,
      result: artifacts.result,
      semanticIndex: artifacts.semanticIndex,
      layout: artifacts.layout,
      region: artifacts.region,
    };

    this.host.updateDocument((document) => {
      if (source && advanceSourceRevision) {
        document.pivotSources[source.id] = {
          ...clonePivotSource(source),
          revision: nextSourceRevision,
        };
      }
      document.pivotTables[pivotTable.id] = cloneSpreadsheetPivotTable(nextPivotTable);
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
      pivotTable: cloneSpreadsheetPivotTable(nextPivotTable),
      resultState: clonePivotTableResultState(resultState),
    };
  }

  private beginExistingPivotComputation(
    pivotTable: SpreadsheetPivotTable,
    definition: PivotDefinition,
    advanceSourceRevision: boolean,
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

    let resolvedSource: ResolvedPivotSource;
    let prepared: PreparedPivotArtifactComputation;
    try {
      resolvedSource = this.resolveSource(source);
      prepared = this.prepareArtifactComputation(
        resolvedSource,
        definition,
        {
          sheetId: pivotTable.sheetId,
          anchor: pivotTable.anchor,
        },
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
              resolvedSource,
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
          advanceSourceRevision,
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
    resolvedSource: ResolvedPivotSource,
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
    try {
      return haveSameResolvedPivotSourceDependencies(
        this.resolveSource(currentSource),
        resolvedSource,
      );
    } catch {
      return false;
    }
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
    let changed = false;
    for (const pivotTableId of pivotTableIds) {
      const pivotTable = this.document.pivotTables[pivotTableId];
      if (!pivotTable) continue;
      const previous = this.resultStates.get(pivotTableId);
      this.resultStates.set(pivotTableId, {
        pivotTableId,
        sourceRevision: previous?.sourceRevision
          ?? this.document.pivotSources[pivotTable.sourceId]?.revision
          ?? 1,
        resultRevision: previous?.resultRevision ?? pivotTable.resultRevision,
        sourceFields: previous?.sourceFields ?? null,
        sourceMembers: previous?.sourceMembers ?? null,
        result: previous?.result ?? null,
        semanticIndex: previous?.semanticIndex ?? null,
        layout: previous?.layout ?? null,
        region: previous?.region ?? null,
        lastRefreshError: {
          ...error,
          ...(error.blockingRegion
            ? { blockingRegion: clonePivotBlockingRegion(error.blockingRegion) }
            : {}),
          pivotTableId,
          sourceId: error.sourceId ?? pivotTable.sourceId,
        },
      });
      changed = true;
    }
    if (changed) this.host.notifyRuntimeChange();
  }

  private createRefreshError(
    error: unknown,
    context: {
      pivotTableId?: PivotTableId;
      sourceId?: PivotSourceId;
    },
  ): PivotRefreshError {
    if (error instanceof PivotSourceResolutionError) {
      return {
        code: "sourceResolution",
        message: error.message,
        ...(context.pivotTableId ? { pivotTableId: context.pivotTableId } : {}),
        ...(context.sourceId || error.sourceId
          ? { sourceId: context.sourceId ?? error.sourceId }
          : {}),
        detailCode: error.code,
      };
    }
    if (error instanceof PivotComputationError) {
      return {
        code: "computation",
        message: error.message,
        ...(context.pivotTableId ? { pivotTableId: context.pivotTableId } : {}),
        ...(context.sourceId ? { sourceId: context.sourceId } : {}),
        detailCode: error.code,
      };
    }
    throw error;
  }

  private createExecutionRefreshError(
    error: unknown,
    context: {
      pivotTableId?: PivotTableId;
      sourceId?: PivotSourceId;
    },
  ): PivotRefreshError {
    if (error instanceof PivotComputationError) {
      return this.createRefreshError(error, context);
    }
    return {
      code: "computation",
      message: error instanceof Error
        ? error.message
        : "PivotTable host computation failed.",
      ...(context.pivotTableId ? { pivotTableId: context.pivotTableId } : {}),
      ...(context.sourceId ? { sourceId: context.sourceId } : {}),
    };
  }

  private computeArtifacts(
    resolvedSource: ResolvedPivotSource,
    definition: PivotDefinition,
    destination: PivotTableDestination,
  ): ComputedPivotArtifacts {
    const prepared = this.prepareArtifactComputation(
      resolvedSource,
      definition,
      destination,
    );
    return this.completeArtifactComputation(
      prepared,
      computePivotOutput(prepared.input),
    );
  }

  private prepareArtifactComputation(
    resolvedSource: ResolvedPivotSource,
    definition: PivotDefinition,
    destination: PivotTableDestination,
    sourceSnapshot = createPivotTableSourceSnapshot(resolvedSource),
  ): PreparedPivotArtifactComputation {
    return {
      destination: {
        sheetId: destination.sheetId,
        anchor: { ...destination.anchor },
      },
      input: {
        fields: resolvedSource.fields,
        records: resolvedSource.records,
        definition,
        locale: this.host.getLocale(),
        numericBackend: this.host.numericBackend,
      },
      sourceFields: resolvedSource.fields,
      sourceSnapshot,
    };
  }

  private completeArtifactComputation(
    prepared: PreparedPivotArtifactComputation,
    computed: PivotComputationOutput,
  ): ComputedPivotArtifacts {
    const sourceFields = computed.fields.map((field) => {
      const sourceFieldId = field.dateGrouping?.sourceFieldId
        ?? field.numericGrouping?.sourceFieldId
        ?? field.manualGrouping?.sourceFieldId
        ?? field.id;
      const sourceField = prepared.sourceFields.find(
        (candidate) => candidate.id === sourceFieldId,
      );
      if (!sourceField) {
        throw new PivotComputationError(
          "invalidDefinition",
          `Computed pivot field "${field.id}" has no resolved source field.`,
        );
      }
      return {
        ...field,
        kind: field.kind ?? sourceField.kind,
        sourceColumn: sourceField.sourceColumn,
        ...(field.dateGrouping
          ? {
              dateGrouping: {
                ...field.dateGrouping,
                ...(field.dateGrouping.memberLabels
                  ? { memberLabels: [...field.dateGrouping.memberLabels] }
                  : {}),
              },
            }
          : {}),
        ...(field.numericGrouping
          ? {
              numericGrouping: {
                sourceFieldId: field.numericGrouping.sourceFieldId,
                start: { ...field.numericGrouping.start },
                end: { ...field.numericGrouping.end },
                step: { ...field.numericGrouping.step },
              },
            }
          : {}),
        ...(field.manualGrouping
          ? {
              manualGrouping: {
                sourceFieldId: field.manualGrouping.sourceFieldId,
                groups: field.manualGrouping.groups.map((group) => ({ ...group })),
              },
            }
          : {}),
      };
    });
    const layout = computePivotTabularLayout({
      fields: sourceFields,
      definition: computed.definition,
      result: computed.result,
    });
    return {
      sourceFields,
      sourceMembers: computed.sourceMembers,
      sourceSnapshot: prepared.sourceSnapshot,
      result: computed.result,
      semanticIndex: createPivotSemanticLookupIndex(
        computed.result,
        sourceFields,
        {
          locale: prepared.input.locale,
          numericBackend: prepared.input.numericBackend
            ?? this.host.numericBackend,
        },
      ),
      layout,
      region: createPivotGeneratedRegion(
        prepared.destination.sheetId,
        prepared.destination.anchor,
        layout,
      ),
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

function createPivotTableSourceSnapshot(
  source: ResolvedPivotSource,
): PivotTableSourceSnapshot {
  return {
    sheetId: source.sheetId,
    fields: source.fields.map((field) => ({ ...field })),
    records: source.records.map((record) => Object.fromEntries(
      Object.entries(record).map(([fieldId, value]) => [
        fieldId,
        value === undefined ? undefined : clonePivotCellValue(value),
      ]),
    )),
    sourceRows: [...source.sourceRows],
  };
}

function clonePivotTableSourceSnapshot(
  source: PivotTableSourceSnapshot,
): PivotTableSourceSnapshot {
  return {
    sheetId: source.sheetId,
    fields: source.fields.map((field) => ({ ...field })),
    records: source.records.map((record) => Object.fromEntries(
      Object.entries(record).map(([fieldId, value]) => [
        fieldId,
        value === undefined ? undefined : clonePivotCellValue(value),
      ]),
    )),
    sourceRows: [...source.sourceRows],
  };
}

function clonePivotDefinitionForDuplicate(
  definition: PivotDefinition,
  pivotTableId: PivotTableId,
): ReturnType<typeof clonePivotDefinition> {
  const clone = clonePivotDefinition(definition);
  return clonePivotDefinition({
    ...clone,
    filters: clone.filters.map((filter, index) => ({
      ...filter,
      id: `${pivotTableId}:filter:${index + 1}`,
    })),
  });
}

function createPivotConditionalFormatRanges(
  state: PivotTableResultState | undefined,
  measureId: string,
): CellRange[] {
  if (!state?.layout || !state.region) return [];
  const rowsByColumn = new Map<number, number[]>();
  for (const cell of state.layout.cells) {
    if (cell.coordinates?.measureId !== measureId) continue;
    const row = state.region.anchor.row + cell.offset.row;
    const col = state.region.anchor.col + cell.offset.col;
    const rows = rowsByColumn.get(col) ?? [];
    rows.push(row);
    rowsByColumn.set(col, rows);
  }

  const ranges: CellRange[] = [];
  for (const [col, unorderedRows] of [...rowsByColumn].sort((a, b) => a[0] - b[0])) {
    const rows = [...new Set(unorderedRows)].sort((a, b) => a - b);
    let start = rows[0];
    let end = rows[0];
    if (start === undefined || end === undefined) continue;
    for (let index = 1; index < rows.length; index += 1) {
      const row = rows[index]!;
      if (row === end + 1) {
        end = row;
        continue;
      }
      ranges.push({
        start: { row: start, col },
        end: { row: end, col },
      });
      start = row;
      end = row;
    }
    ranges.push({
      start: { row: start, col },
      end: { row: end, col },
    });
  }
  return ranges;
}

function setConditionalFormatRules(
  sheet: SpreadsheetDocumentState["sheets"][string],
  rules: readonly ConditionalFormatRule[],
): void {
  if (rules.length === 0) {
    delete sheet.conditionalFormats;
    return;
  }
  sheet.conditionalFormats = rules.map((rule, priority) => ({
    ...rule,
    priority,
  }));
}

function haveSamePivotSourceDependencies(
  left: PivotSource,
  right: PivotSource,
): boolean {
  const leftSnapshot = clonePivotSource(left);
  const rightSnapshot = clonePivotSource(right);
  leftSnapshot.revision = 0;
  rightSnapshot.revision = 0;
  return JSON.stringify(leftSnapshot) === JSON.stringify(rightSnapshot);
}

function haveSameResolvedPivotSourceDependencies(
  left: ResolvedPivotSource,
  right: ResolvedPivotSource,
): boolean {
  return haveSamePivotSourceDependencies(left.source, right.source)
    && JSON.stringify({
      ...left,
      source: undefined,
    }) === JSON.stringify({
      ...right,
      source: undefined,
    });
}

function haveSamePivotTableSourceSnapshot(
  left: PivotTableSourceSnapshot,
  right: PivotTableSourceSnapshot,
): boolean {
  return JSON.stringify(left) === JSON.stringify(right);
}
