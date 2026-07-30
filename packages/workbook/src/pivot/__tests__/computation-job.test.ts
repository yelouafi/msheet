import { numberBackend } from "@msheet/core/numeric";
import { describe, expect, it } from "vitest";
import {
  computePivotResult,
  createPivotComputationJob,
  evaluatePivotComputationBudget,
  PIVOT_COMPUTATION_PERFORMANCE_BUDGET,
  PivotComputationCanceledError,
  runPivotComputationJob,
  type ComputePivotResultInput,
} from "../../index";

function createInput(): ComputePivotResultInput {
  return {
    fields: [
      { id: "region", name: "Region" },
      { id: "sales", name: "Sales" },
    ],
    records: [
      {
        region: "East",
        sales: numberBackend.fromNumber(20),
      },
      {
        region: "West",
        sales: numberBackend.fromNumber(30),
      },
    ],
    definition: {
      rowFieldIds: ["region"],
      columnFieldIds: [],
      filters: [],
      measures: [{
        id: "sales-sum",
        sourceFieldId: "sales",
        caption: "Sum of Sales",
        summarizeBy: "sum",
      }],
    },
    numericBackend: numberBackend,
  };
}

describe("PivotTable computation jobs", () => {
  it("runs base aggregation and value calculations as explicit stages", () => {
    const timestamps = [0, 2, 10, 22, 30, 38];
    const job = createPivotComputationJob(createInput(), {
      now: () => timestamps.shift() ?? 28,
    });

    expect(job.getSnapshot()).toMatchObject({
      status: "ready",
      nextStageId: "prepare",
      completedStageCount: 0,
      totalStageCount: 3,
    });
    expect(job.getResult()).toBeNull();

    expect(job.runNext()).toMatchObject({
      status: "ready",
      nextStageId: "baseAggregation",
      completedStageCount: 1,
      metrics: {
        stageTimings: [{
          stageId: "prepare",
          durationMs: 2,
        }],
        totalDurationMs: 2,
      },
    });
    expect(job.getResult()).toBeNull();

    expect(job.runNext()).toMatchObject({
      status: "ready",
      nextStageId: "valueCalculations",
      completedStageCount: 2,
      metrics: {
        stageTimings: [
          { stageId: "prepare", durationMs: 2 },
          { stageId: "baseAggregation", durationMs: 12 },
        ],
        totalDurationMs: 14,
      },
    });
    expect(job.getResult()).toBeNull();

    expect(job.runNext()).toMatchObject({
      status: "completed",
      nextStageId: null,
      completedStageCount: 3,
      metrics: {
        stageTimings: [
          { stageId: "prepare", durationMs: 2 },
          { stageId: "baseAggregation", durationMs: 12 },
          { stageId: "valueCalculations", durationMs: 8 },
        ],
        totalDurationMs: 22,
      },
    });
    expect(job.getResult()).toEqual(computePivotResult(createInput()));
  });

  it("supports cancellation between stages without exposing a partial result", () => {
    const job = createPivotComputationJob(createInput());

    job.runNext();
    job.runNext();
    job.cancel();

    expect(job.getSnapshot()).toMatchObject({
      status: "canceled",
      nextStageId: null,
      completedStageCount: 2,
    });
    expect(job.getResult()).toBeNull();
    expect(() => runPivotComputationJob(job))
      .toThrowError(PivotComputationCanceledError);
  });

  it("keeps the synchronous adapter on the same job boundary", () => {
    const job = createPivotComputationJob(createInput());
    const result = runPivotComputationJob(job);

    expect(result).toEqual(computePivotResult(createInput()));
    expect(job.getSnapshot()).toMatchObject({
      status: "completed",
      completedStageCount: 3,
    });
  });

  it("evaluates host-task and fixture-throughput budgets independently", () => {
    const budget = PIVOT_COMPUTATION_PERFORMANCE_BUDGET;
    const evaluation = evaluatePivotComputationBudget({
      stageTimings: [
        {
          stageId: "prepare",
          durationMs: 2,
        },
        {
          stageId: "baseAggregation",
          durationMs: budget.maxHostTaskDurationMs + 1,
        },
        {
          stageId: "valueCalculations",
          durationMs: 4,
        },
      ],
      totalDurationMs: budget.nestedAxesTotalDurationMs + 1,
    }, budget.nestedAxesTotalDurationMs);

    expect(evaluation).toEqual({
      hostTaskBudgetMs: 50,
      totalBudgetMs: 650,
      overBudgetStageIds: ["baseAggregation"],
      totalOverBudget: true,
      withinBudget: false,
    });
  });

  it("retains structured validation failures at the base stage", () => {
    const input = createInput();
    const job = createPivotComputationJob({
      ...input,
      definition: {
        ...input.definition,
        grandTotalMode: "invalid" as never,
      },
    });

    expect(() => job.runNext()).toThrowError(
      /Pivot grand-total mode "invalid" is not supported/,
    );
    expect(job.getSnapshot()).toMatchObject({
      status: "failed",
      nextStageId: null,
      completedStageCount: 0,
    });
    expect(job.getResult()).toBeNull();
  });
});
