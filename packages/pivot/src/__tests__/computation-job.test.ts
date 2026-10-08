import { numberBackend } from "@msheet/core/numeric";
import { buildDateSerial } from "@msheet/core/temporal";
import { describe, expect, it } from "vitest";
import {
  computePivotResult,
  createPivotComputationJob,
  evaluatePivotComputationBudget,
  PIVOT_COMPUTATION_PERFORMANCE_BUDGET,
  PivotComputationCanceledError,
  runPivotComputationJob,
  runPivotComputationJobWithOutput,
  type ComputePivotResultInput,
} from "../index";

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
  it("captures caller data before the first stage and retains it between stages", () => {
    const input = createInput();
    const expected = computePivotResult(createInput());
    const members = [{fieldId: "region", value: "East", count: 1}];
    const options = {sourceMembers: members};
    const job = createPivotComputationJob(input, options);
    input.definition.rowFieldIds = [];
    input.fields[0]!.name = "Changed header";
    const sales = input.records[0]!.sales;
    if (sales && typeof sales === "object" && "kind" in sales) sales.value = 900;
    members[0]!.count = 999;
    options.sourceMembers = [];
    job.runNext();
    input.definition.measures[0]!.summarizeBy = "count";
    input.records = [];
    const output = runPivotComputationJobWithOutput(job);
    expect(output.result).toEqual(expected);
    expect(output.fields[0]!.name).toBe("Region");
    expect(output.sourceMembers).toEqual([{fieldId: "region", value: "East", count: 1}]);
  });

  it("does not expose retained result or definition authority through job reads", () => {
    const job = createPivotComputationJob(createInput());
    const output = runPivotComputationJobWithOutput(job);
    const expected = job.getOutput();
    output.definition.rowFieldIds = [];
    output.fields[0]!.name = "Mutated";
    output.result.cells[0]!.value = null;
    job.getResult()!.cells[0]!.value = null;
    expect(job.getOutput()).toEqual(expected);
    expect(job.getResult()).toEqual(expected!.result);
  });

  it("materializes grouping inside the measured prepare stage", () => {
    const job = createPivotComputationJob({
      fields: [
        { id: "date", name: "Date", kind: "date" },
        { id: "sales", name: "Sales", kind: "number" },
      ],
      records: [{
        date: numberBackend.fromNumber(buildDateSerial(2025, 1, 5)),
        sales: numberBackend.fromNumber(20),
      }],
      definition: {
        rowFieldIds: ["date"],
        columnFieldIds: [],
        filters: [],
        measures: [{
          id: "sales-sum",
          sourceFieldId: "sales",
          caption: "Sum of Sales",
          summarizeBy: "sum",
        }],
        dateGroupings: [{
          fieldId: "date",
          levels: ["year", "month"],
        }],
      },
      locale: "en-US",
      numericBackend: numberBackend,
    });

    expect(job.runNext()).toMatchObject({
      status: "ready",
      nextStageId: "baseAggregation",
      metrics: {
        stageTimings: [{ stageId: "prepare" }],
      },
    });
    expect(job.getOutput()).toBeNull();

    const output = runPivotComputationJobWithOutput(job);
    expect(output.definition.rowFieldIds).toEqual([
      "date:date-group:year",
      "date:date-group:month",
    ]);
    expect(output.fields.slice(-2)).toMatchObject([
      { dateGrouping: { level: "year" } },
      { dateGrouping: { level: "month" } },
    ]);
    expect(output.sourceMembers.map((member) => member.fieldId)).toEqual([
      "date",
      "sales",
      "date:date-group:year",
      "date:date-group:month",
    ]);
  });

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
