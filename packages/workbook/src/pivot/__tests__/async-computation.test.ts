import {
  ErrorType,
  SpreadsheetError,
  isError,
} from "@msheet/core/errors";
import { numberBackend } from "@msheet/core/numeric";
import { describe, expect, it } from "vitest";
import {
  computePivotResult,
  createPivotComputationTransportRequest,
  createPivotRangeSource,
  executePivotComputationTransportRequest,
  restorePivotComputationTransportResult,
  SpreadsheetEngine,
  type ComputePivotResultInput,
  type PivotComputationExecution,
  type PivotComputationExecutor,
  type PivotResult,
} from "../../index";

interface DeferredExecution {
  canceled: boolean;
  input: ComputePivotResultInput;
  reject(error: unknown): void;
  resolve(result: PivotResult): void;
}

function createDeferredExecutor(): {
  executions: DeferredExecution[];
  executor: PivotComputationExecutor;
} {
  const executions: DeferredExecution[] = [];
  return {
    executions,
    executor: {
      execute(input): PivotComputationExecution {
        let resolve!: (result: PivotResult) => void;
        let reject!: (error: unknown) => void;
        const result = new Promise<PivotResult>((nextResolve, nextReject) => {
          resolve = nextResolve;
          reject = nextReject;
        });
        const execution: DeferredExecution = {
          canceled: false,
          input,
          reject,
          resolve,
        };
        executions.push(execution);
        return {
          cancel(): void {
            execution.canceled = true;
          },
          result,
        };
      },
    },
  };
}

function createPivotFixture(executor: PivotComputationExecutor): {
  engine: SpreadsheetEngine;
  pivotTableId: string;
  sheetId: string;
} {
  const engine = new SpreadsheetEngine({
    persistence: null,
    rows: 40,
    cols: 12,
    includeDefaultFormulaFunctionPacks: false,
    pivotComputationExecutor: executor,
  });
  const sheetId = engine.getState().sheetOrder[0]!;
  [
    ["Region", "Sales"],
    ["East", "20"],
    ["West", "30"],
  ].forEach((row, rowIndex) => {
    row.forEach((value, colIndex) => {
      engine.setCellInput(sheetId, rowIndex, colIndex, value);
    });
  });
  const sourceId = "async-source";
  engine.addPivotSource(createPivotRangeSource({
    id: sourceId,
    sheetId,
    range: {
      start: { row: 0, col: 0 },
      end: { row: 2, col: 1 },
    },
  }));
  const created = engine.createPivotTable({
    sourceId,
    sheetId,
    anchor: { row: 8, col: 0 },
    definition: {
      rowFieldIds: [`${sourceId}:field:1`],
      columnFieldIds: [],
      filters: [],
      measures: [{
        id: "sales-sum",
        sourceFieldId: `${sourceId}:field:2`,
        caption: "Sum of Sales",
        summarizeBy: "sum",
      }],
    },
  });
  if (!created.ok) throw new Error("Expected PivotTable fixture creation.");
  return {
    engine,
    pivotTableId: created.pivotTable.id,
    sheetId,
  };
}

describe("asynchronous PivotTable computation", () => {
  it("commits a completed definition update atomically", async () => {
    const deferred = createDeferredExecutor();
    const fixture = createPivotFixture(deferred.executor);
    const before = fixture.engine.getPivotTable(fixture.pivotTableId)!;
    const task = fixture.engine.updatePivotTableDefinitionAsync(
      fixture.pivotTableId,
      {
        ...before.definition,
        grandTotalMode: "off",
      },
    );

    expect(deferred.executions).toHaveLength(1);
    expect(
      fixture.engine.getPivotTable(fixture.pivotTableId)?.definition
        .grandTotalMode,
    ).toBe("rowsAndColumns");

    const execution = deferred.executions[0]!;
    execution.resolve(computePivotResult(execution.input));
    const updated = await task.result;

    expect(updated.ok).toBe(true);
    expect(
      fixture.engine.getPivotTable(fixture.pivotTableId)?.definition
        .grandTotalMode,
    ).toBe("off");
    expect(fixture.engine.getPivotTable(fixture.pivotTableId)?.resultRevision)
      .toBe(before.resultRevision + 1);
  });

  it("rejects stale worker results without changing the retained report", async () => {
    const deferred = createDeferredExecutor();
    const fixture = createPivotFixture(deferred.executor);
    const before = fixture.engine.getPivotTable(fixture.pivotTableId)!;
    const previousResult = fixture.engine.getPivotTableResultState(
      fixture.pivotTableId,
    );
    const task = fixture.engine.updatePivotTableDefinitionAsync(
      fixture.pivotTableId,
      {
        ...before.definition,
        grandTotalMode: "off",
      },
    );

    fixture.engine.setCellInput(fixture.sheetId, 1, 1, "25");
    const execution = deferred.executions[0]!;
    execution.resolve(computePivotResult(execution.input));
    const result = await task.result;

    expect(result).toMatchObject({
      ok: false,
      error: { code: "staleComputation" },
    });
    expect(fixture.engine.getPivotTable(fixture.pivotTableId)).toEqual(before);
    expect(fixture.engine.getPivotTableResultState(fixture.pivotTableId))
      .toEqual(previousResult);
  });

  it("cancels without publishing the computed partial result", async () => {
    const deferred = createDeferredExecutor();
    const fixture = createPivotFixture(deferred.executor);
    const before = fixture.engine.getPivotTable(fixture.pivotTableId)!;
    const task = fixture.engine.updatePivotTableDefinitionAsync(
      fixture.pivotTableId,
      {
        ...before.definition,
        grandTotalMode: "off",
      },
    );
    const execution = deferred.executions[0]!;

    task.cancel();
    execution.resolve(computePivotResult(execution.input));
    const result = await task.result;

    expect(execution.canceled).toBe(true);
    expect(result).toMatchObject({
      ok: false,
      error: { code: "computationCanceled" },
    });
    expect(fixture.engine.getPivotTable(fixture.pivotTableId)).toEqual(before);
  });

  it("reports a host executor startup failure through the refresh task", async () => {
    const fixture = createPivotFixture({
      execute(): PivotComputationExecution {
        throw new Error("Host worker unavailable.");
      },
    });
    const before = fixture.engine.getPivotTableResultState(
      fixture.pivotTableId,
    );

    const result = await fixture.engine
      .refreshPivotTableAsync(fixture.pivotTableId)
      .result;

    expect(result).toMatchObject({
      ok: false,
      error: {
        code: "computation",
        message: "Host worker unavailable.",
      },
    });
    expect(result.ok ? null : result.previousResultState).toMatchObject(
      before ?? {},
    );
  });

  it("round-trips spreadsheet errors across the worker transport", () => {
    const input: ComputePivotResultInput = {
      fields: [
        { id: "group", name: "Group" },
        { id: "value", name: "Value" },
      ],
      records: [{
        group: new SpreadsheetError(ErrorType.NA, "Missing group"),
        value: numberBackend.fromNumber(1),
      }],
      definition: {
        rowFieldIds: ["group"],
        columnFieldIds: [],
        filters: [],
        measures: [{
          id: "value-sum",
          sourceFieldId: "value",
          caption: "Sum of Value",
          summarizeBy: "sum",
        }],
      },
      numericBackend: numberBackend,
    };

    const response = executePivotComputationTransportRequest(
      createPivotComputationTransportRequest(input),
    );
    const result = restorePivotComputationTransportResult(response);

    expect(isError(result.rowTree[0]?.value)).toBe(true);
    expect(result.rowTree[0]?.value).toMatchObject({
      type: ErrorType.NA,
      message: "Missing group",
    });
  });
});
