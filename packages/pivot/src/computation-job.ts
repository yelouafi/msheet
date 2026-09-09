import { computePivotBaseAggregation } from "./pipeline/base-aggregation";
import { capturePivotData } from "./captured-data";
import {createPivotAllocationTracker, type PivotAllocationBudget} from "./allocation";
import type {
  PivotBaseAggregationResult,
  PreparedPivotComputationInput,
} from "./pipeline/contracts";
import { preparePivotComputationInput } from "./pipeline/prepare-input";
import { applyPivotValueCalculations } from "./pipeline/value-calculations";
import type {
  ComputePivotResultInput,
  NormalizedPivotDefinition,
  PivotResult,
  PivotSourceField,
} from "./types";
import type { PivotSourceMember } from "./source-member";

export const PIVOT_COMPUTATION_PERFORMANCE_BUDGET = Object.freeze({
  /**
   * Maximum work a cooperative main-thread host should perform without
   * yielding. The synchronous adapter records violations but does not hide
   * them.
   */
  maxHostTaskDurationMs: 50,
  /**
   * Regression ceiling for the deterministic 11,520-row nested-axis fixture.
   * This is a throughput budget, not permission to block the host for 650 ms.
   */
  nestedAxesTotalDurationMs: 650,
  /**
   * End-to-end ceiling for the deterministic 11,520-row date-grouping
   * fixture, including source resolution, grouping preparation, aggregation,
   * layout, placement checks, and commit.
   */
  dateGroupingRefreshTotalDurationMs: 250,
  /**
   * Main-thread ceiling for resolving the same source snapshot and handing
   * raw records to an asynchronous executor. Grouping is not allowed inside
   * this interval.
   */
  dateGroupingHostDispatchDurationMs: 50,
});

export const PIVOT_COMPUTATION_STAGE_IDS = [
  "prepare",
  "baseAggregation",
  "valueCalculations",
] as const;

export type PivotComputationStageId =
  (typeof PIVOT_COMPUTATION_STAGE_IDS)[number];

export type PivotComputationJobStatus =
  | "ready"
  | "running"
  | "completed"
  | "canceled"
  | "failed";

export interface PivotComputationStageTiming {
  stageId: PivotComputationStageId;
  durationMs: number;
}

export interface PivotComputationJobMetrics {
  stageTimings: readonly PivotComputationStageTiming[];
  totalDurationMs: number;
}

export interface PivotComputationBudgetEvaluation {
  hostTaskBudgetMs: number;
  totalBudgetMs?: number;
  overBudgetStageIds: readonly PivotComputationStageId[];
  totalOverBudget: boolean;
  withinBudget: boolean;
}

export interface PivotComputationJobSnapshot {
  status: PivotComputationJobStatus;
  nextStageId: PivotComputationStageId | null;
  completedStageCount: number;
  totalStageCount: number;
  metrics: PivotComputationJobMetrics;
}

export interface PivotComputationJob {
  cancel(): void;
  getOutput(): PivotComputationOutput | null;
  getResult(): PivotResult | null;
  getSnapshot(): PivotComputationJobSnapshot;
  runNext(): PivotComputationJobSnapshot;
}

export interface PivotComputationExecution {
  cancel(): void;
  result: Promise<PivotComputationOutput>;
  /** Required after settlement when an allocation limit was requested. */
  readonly allocatedCells?: number;
}

export interface PivotComputationExecutionOptions {
  readonly allocationLimit?: number;
}

export interface PivotComputationOutput {
  definition: NormalizedPivotDefinition;
  fields: readonly PivotSourceField[];
  result: PivotResult;
  sourceMembers: readonly PivotSourceMember[];
}

/**
 * Host-provided execution policy. Workbook owns the computation input and
 * semantics; browser workers, server workers, or test fakes own execution.
 */
export interface PivotComputationExecutor {
  /** Opt in to deeply frozen dataset inputs whose identities may be reused for
   * unchanged captured fields and records. Definitions remain per invocation.
   * Omission preserves detached, mutable host inputs. */
  readonly acceptsImmutableDataset?: true;
  execute(input: ComputePivotResultInput, options?: PivotComputationExecutionOptions): PivotComputationExecution;
}

export interface CreatePivotComputationJobOptions {
  now?: () => number;
  sourceMembers?: readonly PivotSourceMember[];
  allocation?: PivotAllocationBudget;
}

export class PivotComputationCanceledError extends Error {
  constructor() {
    super("Pivot computation was canceled.");
    this.name = "PivotComputationCanceledError";
  }
}

interface PivotComputationJobState {
  baseResult: PivotBaseAggregationResult | null;
  completedStageCount: number;
  preparedInput: PreparedPivotComputationInput | null;
  result: PivotResult | null;
  stageTimings: PivotComputationStageTiming[];
  status: PivotComputationJobStatus;
}

function createMetrics(
  stageTimings: readonly PivotComputationStageTiming[],
): PivotComputationJobMetrics {
  return {
    stageTimings: stageTimings.map((timing) => ({ ...timing })),
    totalDurationMs: stageTimings.reduce(
      (total, timing) => total + timing.durationMs,
      0,
    ),
  };
}

export function evaluatePivotComputationBudget(
  metrics: PivotComputationJobMetrics,
  totalBudgetMs?: number,
): PivotComputationBudgetEvaluation {
  const hostTaskBudgetMs =
    PIVOT_COMPUTATION_PERFORMANCE_BUDGET.maxHostTaskDurationMs;
  const overBudgetStageIds = metrics.stageTimings
    .filter((timing) => timing.durationMs > hostTaskBudgetMs)
    .map((timing) => timing.stageId);
  const totalOverBudget = totalBudgetMs !== undefined
    && metrics.totalDurationMs > totalBudgetMs;
  return {
    hostTaskBudgetMs,
    ...(totalBudgetMs !== undefined ? { totalBudgetMs } : {}),
    overBudgetStageIds,
    totalOverBudget,
    withinBudget: overBudgetStageIds.length === 0 && !totalOverBudget,
  };
}

/**
 * Creates a host-neutral, cooperatively stepped PivotTable computation.
 *
 * The job owns no timers, promises, workers, or browser APIs. A host decides
 * when to call `runNext`, whether that is synchronously, between event-loop
 * turns, or inside another execution environment.
 */
export function createPivotComputationJob(
  input: ComputePivotResultInput,
  options: CreatePivotComputationJobOptions = {},
): PivotComputationJob {
  const now = options.now ?? Date.now;
  const reserveCells = options.allocation?.reserveCells;
  const allocation = reserveCells ? Object.freeze({reserveCells}) : undefined;
  // A job may be paused between stages. Capture data at submission, and keep
  // executable numeric policy separate from the owned data graph.
  const { numericBackend, ...data } = input;
  const capturedInput: ComputePivotResultInput = {
    ...capturePivotData(data, allocation),
    ...(numericBackend ? { numericBackend: Object.freeze({ ...numericBackend }) } : {}),
  };
  const sourceMembers = capturePivotData(options.sourceMembers, allocation);
  const state: PivotComputationJobState = {
    baseResult: null,
    completedStageCount: 0,
    preparedInput: null,
    result: null,
    stageTimings: [],
    status: "ready",
  };

  const getSnapshot = (): PivotComputationJobSnapshot => ({
    status: state.status,
    nextStageId:
      state.status === "ready" || state.status === "running"
        ? PIVOT_COMPUTATION_STAGE_IDS[state.completedStageCount] ?? null
        : null,
    completedStageCount: state.completedStageCount,
    totalStageCount: PIVOT_COMPUTATION_STAGE_IDS.length,
    metrics: createMetrics(state.stageTimings),
  });

  return {
    cancel(): void {
      if (state.status === "completed" || state.status === "failed") return;
      state.status = "canceled";
    },

    getResult(): PivotResult | null {
      return capturePivotData(state.result);
    },

    getOutput(): PivotComputationOutput | null {
      return state.result && state.preparedInput
        ? capturePivotData({
            definition: state.preparedInput.definition,
            fields: state.preparedInput.fields,
            result: state.result,
            sourceMembers: state.preparedInput.sourceMembers,
          })
        : null;
    },

    getSnapshot,

    runNext(): PivotComputationJobSnapshot {
      if (
        state.status === "completed"
        || state.status === "canceled"
        || state.status === "failed"
      ) {
        return getSnapshot();
      }

      const stageId =
        PIVOT_COMPUTATION_STAGE_IDS[state.completedStageCount];
      if (!stageId) {
        state.status = "completed";
        return getSnapshot();
      }

      state.status = "running";
      const startedAt = now();
      try {
        if (stageId === "prepare") {
          state.preparedInput = preparePivotComputationInput(
            capturedInput,
            {...(sourceMembers ? {sourceMembers} : {}), allocation},
          );
          state.preparedInput = {...state.preparedInput, allocation};
        } else if (stageId === "baseAggregation") {
          if (!state.preparedInput) {
            throw new Error(
              "Pivot base aggregation requires prepared input.",
            );
          }
          state.baseResult = computePivotBaseAggregation(state.preparedInput);
        } else {
          if (!state.baseResult || !state.preparedInput) {
            throw new Error(
              "Pivot value calculations require a base aggregation result.",
            );
          }
          state.result = applyPivotValueCalculations({
            baseResult: state.baseResult,
            definition: state.preparedInput.definition,
            numericBackend: state.preparedInput.numericBackend,
            allocation,
          });
        }
      } catch (error) {
        state.status = "failed";
        throw error;
      } finally {
        state.stageTimings.push({
          stageId,
          durationMs: Math.max(0, now() - startedAt),
        });
      }

      state.completedStageCount += 1;
      state.status = state.completedStageCount
        === PIVOT_COMPUTATION_STAGE_IDS.length
        ? "completed"
        : "ready";
      return getSnapshot();
    },
  };
}

/**
 * Transitional synchronous adapter used by the current workbook API.
 *
 * All callers still cross the computation-job boundary, while future hosts
 * can schedule `runNext` without changing aggregation or value semantics.
 */
export function runPivotComputationJob(
  job: PivotComputationJob,
): PivotResult {
  return runPivotComputationJobWithOutput(job).result;
}

export function runPivotComputationJobWithOutput(
  job: PivotComputationJob,
): PivotComputationOutput {
  let snapshot = job.getSnapshot();
  while (snapshot.status === "ready" || snapshot.status === "running") {
    snapshot = job.runNext();
  }
  if (snapshot.status === "canceled") {
    throw new PivotComputationCanceledError();
  }
  const output = job.getOutput();
  if (!output) {
    throw new Error("Pivot computation completed without output.");
  }
  return output;
}

/**
 * Default executor for headless hosts and tests. It preserves the async task
 * contract but still runs computation on the calling JavaScript thread.
 */
export const synchronousPivotComputationExecutor: PivotComputationExecutor = {
  execute(input, options = {}): PivotComputationExecution {
    let canceled = false;
    const tracker = createPivotAllocationTracker(options.allocationLimit);
    let job: PivotComputationJob;
    try { job = createPivotComputationJob(input, {allocation: tracker.allocation}); }
    catch (error) {
      return {cancel() {}, result: Promise.reject(error), get allocatedCells() {return tracker.used;}};
    }
    return {
      cancel(): void {
        canceled = true;
      },
      result: Promise.resolve().then(() => {
        if (canceled) throw new PivotComputationCanceledError();
        return runPivotComputationJobWithOutput(job);
      }),
      get allocatedCells() {return tracker.used;},
    };
  },
};
