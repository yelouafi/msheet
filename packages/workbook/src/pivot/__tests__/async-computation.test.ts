import {
  ErrorType,
  SpreadsheetError,
  isError,
} from "@msheet/core/errors";
import {
  isNumericValue,
  numberBackend,
  numericToApproxNumber,
} from "@msheet/core/numeric";
import { buildDateSerial } from "@msheet/core/temporal";
import { describe, expect, it, vi } from "vitest";
import {
  computePivotOutput,
  createPivotComputationTransportRequest,
  createPivotRangeSource,
  executePivotComputationTransportRequest,
  restorePivotComputationTransportOutput,
  restorePivotComputationTransportResult,
  SpreadsheetEngine,
  type ComputePivotResultInput,
  type PivotComputationExecution,
  type PivotComputationExecutor,
  type PivotComputationOutput,
  type PivotComputationTransportDatasetCache,
  type PivotTableResultState,
} from "../../index";
import { WorkbookKernel } from "../../WorkbookKernel";

interface DeferredExecution {
  canceled: boolean;
  input: ComputePivotResultInput;
  reject(error: unknown): void;
  resolve(result: PivotComputationOutput): void;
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
        let resolve!: (result: PivotComputationOutput) => void;
        let reject!: (error: unknown) => void;
        const result = new Promise<PivotComputationOutput>(
          (nextResolve, nextReject) => {
          resolve = nextResolve;
          reject = nextReject;
          },
        );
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

function grandTotal(state: PivotTableResultState | undefined): number | null {
  const value = state?.result?.cells.find(
    (cell) => cell.role === "grandTotal",
  )?.value;
  return value && isNumericValue(value)
    ? numericToApproxNumber(value)
    : null;
}

describe("asynchronous PivotTable computation", () => {
  it("owns retained executor output before publishing a result revision", async () => {
    const deferred = createDeferredExecutor();
    const fixture = createPivotFixture(deferred.executor);
    const task = fixture.engine.refreshPivotTableAsync(fixture.pivotTableId);
    const execution = deferred.executions[0]!;
    const retainedOutput = computePivotOutput(execution.input);
    execution.resolve(retainedOutput);
    await expect(task.result).resolves.toMatchObject({ ok: true });
    expect(grandTotal(fixture.engine.getPivotTableResultState(fixture.pivotTableId)))
      .toBe(50);
    const revision = fixture.engine.getRuntimeRevision();
    const retainedGrandTotal = retainedOutput.result.cells.find(
      (cell) => cell.role === "grandTotal",
    )?.value;
    if (!retainedGrandTotal || !isNumericValue(retainedGrandTotal)) {
      throw new Error("Expected retained numeric grand total.");
    }

    retainedGrandTotal.value = 500;

    expect(grandTotal(fixture.engine.getPivotTableResultState(fixture.pivotTableId)))
      .toBe(50);
    expect(fixture.engine.getRuntimeRevision()).toBe(revision);
  });

  it("does not expose source-cache records through executor input", async () => {
    const deferred = createDeferredExecutor();
    const fixture = createPivotFixture(deferred.executor);
    const task = fixture.engine.refreshPivotTableAsync(fixture.pivotTableId);
    const execution = deferred.executions[0]!;
    const revision = fixture.engine.getRuntimeRevision();
    const salesFieldId = "async-source:field:2";
    const retainedValue = execution.input.records[0]?.[salesFieldId];
    if (!retainedValue || !isNumericValue(retainedValue)) {
      throw new Error("Expected retained executor source value.");
    }

    (execution.input.fields[0] as { name: string }).name = "Hostile";
    retainedValue.value = 200;

    const cached = fixture.engine.getCachedResolvedPivotSource("async-source");
    expect(cached?.fields[0]?.name).toBe("Region");
    expect(cached?.records[0]?.[salesFieldId])
      .toEqual({ kind: "number", value: 20 });
    expect(fixture.engine.getRuntimeRevision()).toBe(revision);

    task.cancel();
    execution.resolve(computePivotOutput(execution.input));
    await expect(task.result).resolves.toMatchObject({
      ok: false,
      error: { code: "computationCanceled" },
    });
  });

  it("applies slicer mutations through the executor and publishes them atomically", async () => {
    const deferred = createDeferredExecutor();
    const fixture = createPivotFixture(deferred.executor);
    const slicer = fixture.engine.createPivotSlicerSheetObject(fixture.sheetId, {
      anchor: { cell: { row: 8, col: 5 } },
      fieldId: "async-source:field:1",
      pivotTableId: fixture.pivotTableId,
    });
    if (!slicer) throw new Error("Expected slicer creation.");

    const task = fixture.engine.setPivotSlicerSelectionAsync(
      slicer.id,
      ["string:4:East"],
    );
    expect(deferred.executions).toHaveLength(1);
    expect(fixture.engine.isPivotTableComputing(fixture.pivotTableId)).toBe(true);
    const pendingObject = fixture.engine.getSheetObject(slicer.id);
    if (!pendingObject || pendingObject.kind !== "slicer") {
      throw new Error("Expected pending slicer.");
    }
    expect(pendingObject.slicer.selectedMemberKeys).toBeUndefined();
    expect(grandTotal(fixture.engine.getPivotTableResultState(fixture.pivotTableId)))
      .toBe(50);

    deferred.executions[0]!.resolve(
      computePivotOutput(deferred.executions[0]!.input),
    );
    await expect(task.result).resolves.toMatchObject({
      ok: true,
      changed: true,
      object: { slicer: { selectedMemberKeys: ["string:4:East"] } },
    });
    expect(fixture.engine.isPivotTableComputing(fixture.pivotTableId)).toBe(false);
    expect(grandTotal(fixture.engine.getPivotTableResultState(fixture.pivotTableId)))
      .toBe(20);
  });

  it("keeps slicer state unchanged and exposes worker failures", async () => {
    const deferred = createDeferredExecutor();
    const fixture = createPivotFixture(deferred.executor);
    const slicer = fixture.engine.createPivotSlicerSheetObject(fixture.sheetId, {
      anchor: { cell: { row: 8, col: 5 } },
      fieldId: "async-source:field:1",
      pivotTableId: fixture.pivotTableId,
    });
    if (!slicer) throw new Error("Expected slicer creation.");

    const task = fixture.engine.setPivotSlicerSelectionAsync(
      slicer.id,
      ["string:4:East"],
    );
    deferred.executions[0]!.reject(new Error("Slicer worker failed."));
    await expect(task.result).resolves.toMatchObject({
      ok: false,
      code: "pivotRefreshFailed",
      error: { code: "computation" },
    });
    const stored = fixture.engine.getSheetObject(slicer.id);
    if (!stored || stored.kind !== "slicer") {
      throw new Error("Expected stored slicer.");
    }
    expect(stored.slicer.selectedMemberKeys).toBeUndefined();
    expect(fixture.engine.getPivotTableResultState(fixture.pivotTableId)?.lastRefreshError)
      .toMatchObject({ code: "computation" });
  });

  it("cancels slicer batches without publishing partial state", async () => {
    const deferred = createDeferredExecutor();
    const fixture = createPivotFixture(deferred.executor);
    const slicer = fixture.engine.createPivotSlicerSheetObject(fixture.sheetId, {
      anchor: { cell: { row: 8, col: 5 } },
      fieldId: "async-source:field:1",
      pivotTableId: fixture.pivotTableId,
    });
    if (!slicer) throw new Error("Expected slicer creation.");

    const task = fixture.engine.setPivotSlicerSelectionAsync(
      slicer.id,
      ["string:4:East"],
    );
    task.cancel();
    expect(deferred.executions[0]?.canceled).toBe(true);
    deferred.executions[0]!.resolve(
      computePivotOutput(deferred.executions[0]!.input),
    );
    await expect(task.result).resolves.toMatchObject({
      ok: false,
      error: { code: "computationCanceled" },
    });
    const stored = fixture.engine.getSheetObject(slicer.id);
    expect(stored?.kind).toBe("slicer");
    expect(stored?.kind === "slicer" ? stored.slicer.selectedMemberKeys : null)
      .toBeUndefined();
  });

  it("aborts a slicer batch when its initiating object is removed", async () => {
    const deferred = createDeferredExecutor();
    const fixture = createPivotFixture(deferred.executor);
    const slicer = fixture.engine.createPivotSlicerSheetObject(fixture.sheetId, {
      anchor: { cell: { row: 8, col: 5 } },
      fieldId: "async-source:field:1",
      pivotTableId: fixture.pivotTableId,
    });
    if (!slicer) throw new Error("Expected slicer creation.");

    const task = fixture.engine.setPivotSlicerSelectionAsync(
      slicer.id,
      ["string:4:East"],
    );
    expect(fixture.engine.removeSheetObject(slicer.id)).toBe(true);
    deferred.executions[0]!.resolve(
      computePivotOutput(deferred.executions[0]!.input),
    );

    await expect(task.result).resolves.toMatchObject({
      ok: false,
      code: "pivotRefreshFailed",
      error: { code: "staleComputation" },
    });
    expect(fixture.engine.getSheetObject(slicer.id)).toBeUndefined();
    expect(fixture.engine.getPivotTable(fixture.pivotTableId)?.definition.filters)
      .toEqual([]);
  });

  it("aborts a slicer batch when its connections change before commit", async () => {
    const deferred = createDeferredExecutor();
    const fixture = createPivotFixture(deferred.executor);
    const firstPivotTable = fixture.engine.getPivotTable(fixture.pivotTableId)!;
    const second = fixture.engine.createPivotTable({
      sourceId: firstPivotTable.sourceId,
      sheetId: fixture.sheetId,
      anchor: { row: 15, col: 0 },
      definition: firstPivotTable.definition,
    });
    if (!second.ok) throw new Error("Expected second PivotTable creation.");
    const slicer = fixture.engine.createPivotSlicerSheetObject(fixture.sheetId, {
      anchor: { cell: { row: 8, col: 5 } },
      fieldId: "async-source:field:1",
      pivotTableId: fixture.pivotTableId,
    });
    if (!slicer) throw new Error("Expected slicer creation.");

    const task = fixture.engine.setPivotSlicerSelectionAsync(
      slicer.id,
      ["string:4:East"],
    );
    expect(fixture.engine.setPivotSlicerConnections(
      slicer.id,
      [second.pivotTable.id],
    )).toMatchObject({
      slicer: { pivotTableIds: [second.pivotTable.id] },
    });
    deferred.executions[0]!.resolve(
      computePivotOutput(deferred.executions[0]!.input),
    );

    await expect(task.result).resolves.toMatchObject({
      ok: false,
      code: "pivotRefreshFailed",
      error: { code: "staleComputation" },
    });
    expect(fixture.engine.getPivotTable(fixture.pivotTableId)?.definition.filters)
      .toEqual([]);
    expect(fixture.engine.getPivotTable(second.pivotTable.id)?.definition.filters)
      .toEqual([]);
  });

  it("refreshes a batch through the executor and publishes it atomically", async () => {
    const deferred = createDeferredExecutor();
    const fixture = createPivotFixture(deferred.executor);
    const first = fixture.engine.getPivotTable(fixture.pivotTableId)!;
    const second = fixture.engine.createPivotTable({
      sourceId: first.sourceId,
      sheetId: fixture.sheetId,
      anchor: { row: 8, col: 5 },
      definition: first.definition,
    });
    if (!second.ok) throw new Error("Expected second PivotTable fixture.");

    fixture.engine.setCellInput(fixture.sheetId, 1, 1, "25");
    const sourceRevision = fixture.engine.getPivotSource(first.sourceId)!.revision;
    const firstResultRevision = first.resultRevision;
    const secondResultRevision = second.pivotTable.resultRevision;
    const task = fixture.engine.refreshAllPivotTablesAsync();

    expect(deferred.executions).toHaveLength(0);
    await vi.waitFor(() => expect(deferred.executions).toHaveLength(2));
    expect(fixture.engine.getPivotSource(first.sourceId)?.revision)
      .toBe(sourceRevision);

    deferred.executions[0]!.resolve(
      computePivotOutput(deferred.executions[0]!.input),
    );
    await Promise.resolve();
    expect(fixture.engine.getPivotTable(first.id)?.resultRevision)
      .toBe(firstResultRevision);
    expect(fixture.engine.getPivotTable(second.pivotTable.id)?.resultRevision)
      .toBe(secondResultRevision);

    deferred.executions[1]!.resolve(
      computePivotOutput(deferred.executions[1]!.input),
    );
    await expect(task.result).resolves.toMatchObject({
      ok: true,
      sources: [{ id: first.sourceId, revision: sourceRevision + 1 }],
      pivotTables: [
        { id: first.id, resultRevision: firstResultRevision + 1 },
        {
          id: second.pivotTable.id,
          resultRevision: secondResultRevision + 1,
        },
      ],
    });
  });

  it("attributes a batch worker rejection to its PivotTable", async () => {
    const deferred = createDeferredExecutor();
    const fixture = createPivotFixture(deferred.executor);
    const first = fixture.engine.getPivotTable(fixture.pivotTableId)!;
    const secondSourceId = "async-source-2";
    fixture.engine.addPivotSource(createPivotRangeSource({
      id: secondSourceId,
      sheetId: fixture.sheetId,
      range: {
        start: { row: 0, col: 0 },
        end: { row: 2, col: 1 },
      },
    }));
    const second = fixture.engine.createPivotTable({
      sourceId: secondSourceId,
      sheetId: fixture.sheetId,
      anchor: { row: 8, col: 5 },
      definition: {
        rowFieldIds: [`${secondSourceId}:field:1`],
        columnFieldIds: [],
        filters: [],
        measures: [{
          id: "sales-sum-2",
          sourceFieldId: `${secondSourceId}:field:2`,
          caption: "Sum of Sales",
          summarizeBy: "sum",
        }],
      },
    });
    if (!second.ok) throw new Error("Expected second PivotTable fixture.");

    const task = fixture.engine.refreshAllPivotTablesAsync();
    await vi.waitFor(() => expect(deferred.executions).toHaveLength(2));
    expect(deferred.executions[1]!.input.fields[0]?.id)
      .toBe(`${secondSourceId}:field:1`);

    deferred.executions[1]!.reject(new Error("Second worker failed."));

    await expect(task.result).resolves.toMatchObject({
      ok: false,
      error: {
        code: "computation",
        message: "Second worker failed.",
        pivotTableId: second.pivotTable.id,
        sourceId: secondSourceId,
      },
    });
    expect(deferred.executions[0]!.canceled).toBe(true);
    expect(
      fixture.engine.getPivotTableResultState(first.id)?.lastRefreshError,
    ).toBeUndefined();
    expect(
      fixture.engine.getPivotTableResultState(second.pivotTable.id)
        ?.lastRefreshError,
    ).toMatchObject({
      pivotTableId: second.pivotTable.id,
      sourceId: secondSourceId,
    });
  });

  it("skips unrelated automatic-source checks and defers affected refreshes", async () => {
    const deferred = createDeferredExecutor();
    const fixture = createPivotFixture(deferred.executor);
    const pivotTable = fixture.engine.getPivotTable(fixture.pivotTableId)!;

    fixture.engine.setPivotSourceRefreshPolicy(
      pivotTable.sourceId,
      "onSourceChange",
    );
    await Promise.resolve();
    await Promise.resolve();
    expect(deferred.executions).toHaveLength(0);
    const resolveSource = vi.spyOn(WorkbookKernel.prototype, "resolvePivotSource");

    fixture.engine.setCellInput(fixture.sheetId, 20, 10, "unrelated");
    expect(deferred.executions).toHaveLength(0);
    await Promise.resolve();
    await Promise.resolve();
    expect(deferred.executions).toHaveLength(0);
    expect(resolveSource).not.toHaveBeenCalled();

    const previousRevision = pivotTable.resultRevision;
    fixture.engine.setCellInput(fixture.sheetId, 1, 1, "25");
    expect(deferred.executions).toHaveLength(0);
    expect(fixture.engine.getPivotTable(pivotTable.id)?.resultRevision)
      .toBe(previousRevision);
    await vi.waitFor(() => expect(deferred.executions).toHaveLength(1));
    expect(resolveSource).toHaveBeenCalledTimes(1);
    const execution = deferred.executions[0]!;
    execution.resolve(computePivotOutput(execution.input));
    await vi.waitFor(() => {
      expect(fixture.engine.getPivotTable(pivotTable.id)?.resultRevision)
        .toBe(previousRevision + 1);
    });
  });

  it("cancels an in-flight automatic refresh before an explicit refresh", async () => {
    const deferred = createDeferredExecutor();
    const fixture = createPivotFixture(deferred.executor);
    const pivotTable = fixture.engine.getPivotTable(fixture.pivotTableId)!;
    fixture.engine.setPivotSourceRefreshPolicy(
      pivotTable.sourceId,
      "onSourceChange",
    );
    await Promise.resolve();
    await Promise.resolve();
    expect(deferred.executions).toHaveLength(0);

    fixture.engine.setCellInput(fixture.sheetId, 1, 1, "25");
    await vi.waitFor(() => expect(deferred.executions).toHaveLength(1));
    const automaticExecution = deferred.executions[0]!;

    const explicitTask = fixture.engine.refreshPivotTableAsync(pivotTable.id);
    expect(automaticExecution.canceled).toBe(true);
    expect(deferred.executions).toHaveLength(2);
    const explicitExecution = deferred.executions[1]!;

    automaticExecution.resolve(computePivotOutput(automaticExecution.input));
    await Promise.resolve();
    explicitExecution.resolve(computePivotOutput(explicitExecution.input));

    await expect(explicitTask.result).resolves.toMatchObject({ ok: true });
    expect(fixture.engine.getPivotTable(pivotTable.id)?.resultRevision)
      .toBe(pivotTable.resultRevision + 1);
  });

  it("replans an in-flight automatic refresh after moving a PivotTable", async () => {
    const deferred = createDeferredExecutor();
    const fixture = createPivotFixture(deferred.executor);
    const pivotTable = fixture.engine.getPivotTable(fixture.pivotTableId)!;
    fixture.engine.setPivotSourceRefreshPolicy(
      pivotTable.sourceId,
      "onSourceChange",
    );
    await Promise.resolve();
    await Promise.resolve();

    fixture.engine.setCellInput(fixture.sheetId, 1, 1, "25");
    await vi.waitFor(() => expect(deferred.executions).toHaveLength(1));
    const supersededExecution = deferred.executions[0]!;

    const moved = fixture.engine.movePivotTable(pivotTable.id, {
      sheetId: fixture.sheetId,
      anchor: { row: 16, col: 0 },
    });
    expect(moved).toMatchObject({
      ok: true,
      pivotTable: { anchor: { row: 16, col: 0 } },
    });
    expect(supersededExecution.canceled).toBe(true);
    await vi.waitFor(() => expect(deferred.executions).toHaveLength(2));
    const replannedExecution = deferred.executions[1]!;

    supersededExecution.resolve(computePivotOutput(supersededExecution.input));
    replannedExecution.resolve(computePivotOutput(replannedExecution.input));

    await vi.waitFor(() => {
      expect(fixture.engine.getPivotSource(pivotTable.sourceId)?.revision)
        .toBe(2);
    });
    expect(fixture.engine.getPivotTable(pivotTable.id)).toMatchObject({
      anchor: { row: 16, col: 0 },
      resultRevision: pivotTable.resultRevision + 1,
    });
    const resultState = fixture.engine.getPivotTableResultState(pivotTable.id);
    expect(resultState?.sourceRevision).toBe(2);
    expect(resultState?.region?.anchor).toEqual({ row: 16, col: 0 });
    expect(grandTotal(resultState)).toBe(55);
  });

  it("replans an in-flight automatic refresh after duplicating a PivotTable", async () => {
    const deferred = createDeferredExecutor();
    const fixture = createPivotFixture(deferred.executor);
    const pivotTable = fixture.engine.getPivotTable(fixture.pivotTableId)!;
    fixture.engine.setPivotSourceRefreshPolicy(
      pivotTable.sourceId,
      "onSourceChange",
    );
    await Promise.resolve();
    await Promise.resolve();

    fixture.engine.setCellInput(fixture.sheetId, 1, 1, "25");
    await vi.waitFor(() => expect(deferred.executions).toHaveLength(1));
    const supersededExecution = deferred.executions[0]!;

    const duplicated = fixture.engine.duplicatePivotTable(pivotTable.id, {
      sheetId: fixture.sheetId,
      anchor: { row: 16, col: 0 },
    });
    if (!duplicated.ok) {
      throw new Error("Expected PivotTable duplication to succeed.");
    }
    expect(supersededExecution.canceled).toBe(true);
    await vi.waitFor(() => expect(deferred.executions).toHaveLength(3));

    supersededExecution.resolve(computePivotOutput(supersededExecution.input));
    for (const execution of deferred.executions.slice(1)) {
      execution.resolve(computePivotOutput(execution.input));
    }

    await vi.waitFor(() => {
      expect(fixture.engine.getPivotSource(pivotTable.sourceId)?.revision)
        .toBe(2);
    });
    const originalState = fixture.engine.getPivotTableResultState(pivotTable.id);
    const duplicateState = fixture.engine.getPivotTableResultState(
      duplicated.pivotTable.id,
    );
    expect(originalState?.sourceRevision).toBe(2);
    expect(duplicateState?.sourceRevision).toBe(2);
    expect(grandTotal(originalState)).toBe(55);
    expect(grandTotal(duplicateState)).toBe(55);
  });

  it("replans an in-flight automatic refresh after creating a PivotTable", async () => {
    const deferred = createDeferredExecutor();
    const fixture = createPivotFixture(deferred.executor);
    const pivotTable = fixture.engine.getPivotTable(fixture.pivotTableId)!;
    fixture.engine.setPivotSourceRefreshPolicy(
      pivotTable.sourceId,
      "onSourceChange",
    );
    await Promise.resolve();
    await Promise.resolve();

    fixture.engine.setCellInput(fixture.sheetId, 1, 1, "25");
    await vi.waitFor(() => expect(deferred.executions).toHaveLength(1));
    const supersededExecution = deferred.executions[0]!;

    const created = fixture.engine.createPivotTable({
      sourceId: pivotTable.sourceId,
      sheetId: fixture.sheetId,
      anchor: { row: 16, col: 0 },
      definition: pivotTable.definition,
    });
    if (!created.ok) {
      throw new Error("Expected PivotTable creation to succeed.");
    }
    expect(supersededExecution.canceled).toBe(true);
    await vi.waitFor(() => expect(deferred.executions).toHaveLength(3));

    supersededExecution.resolve(computePivotOutput(supersededExecution.input));
    for (const execution of deferred.executions.slice(1)) {
      execution.resolve(computePivotOutput(execution.input));
    }

    await vi.waitFor(() => {
      expect(fixture.engine.getPivotSource(pivotTable.sourceId)?.revision)
        .toBe(2);
    });
    const originalState = fixture.engine.getPivotTableResultState(pivotTable.id);
    const createdState = fixture.engine.getPivotTableResultState(
      created.pivotTable.id,
    );
    expect(originalState?.sourceRevision).toBe(2);
    expect(createdState?.sourceRevision).toBe(2);
    expect(grandTotal(originalState)).toBe(55);
    expect(grandTotal(createdState)).toBe(55);
  });

  it("replans an in-flight automatic refresh after renaming a PivotTable", async () => {
    const deferred = createDeferredExecutor();
    const fixture = createPivotFixture(deferred.executor);
    const pivotTable = fixture.engine.getPivotTable(fixture.pivotTableId)!;
    fixture.engine.setPivotSourceRefreshPolicy(
      pivotTable.sourceId,
      "onSourceChange",
    );
    await Promise.resolve();
    await Promise.resolve();

    fixture.engine.setCellInput(fixture.sheetId, 1, 1, "25");
    await vi.waitFor(() => expect(deferred.executions).toHaveLength(1));
    const supersededExecution = deferred.executions[0]!;

    expect(fixture.engine.renamePivotTable(pivotTable.id, "Renamed PivotTable"))
      .toBe(true);
    expect(supersededExecution.canceled).toBe(true);
    await vi.waitFor(() => expect(deferred.executions).toHaveLength(2));
    const replannedExecution = deferred.executions[1]!;

    supersededExecution.resolve(computePivotOutput(supersededExecution.input));
    replannedExecution.resolve(computePivotOutput(replannedExecution.input));

    await vi.waitFor(() => {
      expect(fixture.engine.getPivotSource(pivotTable.sourceId)?.revision)
        .toBe(2);
    });
    expect(fixture.engine.getPivotTable(pivotTable.id)).toMatchObject({
      name: "Renamed PivotTable",
      resultRevision: pivotTable.resultRevision + 1,
    });
    const resultState = fixture.engine.getPivotTableResultState(pivotTable.id);
    expect(resultState?.sourceRevision).toBe(2);
    expect(grandTotal(resultState)).toBe(55);
  });

  it("replans an in-flight automatic refresh after removing a PivotTable", async () => {
    const deferred = createDeferredExecutor();
    const fixture = createPivotFixture(deferred.executor);
    const pivotTable = fixture.engine.getPivotTable(fixture.pivotTableId)!;
    const duplicated = fixture.engine.duplicatePivotTable(pivotTable.id, {
      sheetId: fixture.sheetId,
      anchor: { row: 16, col: 0 },
    });
    if (!duplicated.ok) {
      throw new Error("Expected PivotTable duplication to succeed.");
    }
    fixture.engine.setPivotSourceRefreshPolicy(
      pivotTable.sourceId,
      "onSourceChange",
    );
    await Promise.resolve();
    await Promise.resolve();

    fixture.engine.setCellInput(fixture.sheetId, 1, 1, "25");
    await vi.waitFor(() => expect(deferred.executions).toHaveLength(2));
    const supersededExecutions = deferred.executions.slice();

    expect(fixture.engine.removePivotTable(duplicated.pivotTable.id)).toBe(true);
    expect(supersededExecutions.every((execution) => execution.canceled))
      .toBe(true);
    await vi.waitFor(() => expect(deferred.executions).toHaveLength(3));
    const replannedExecution = deferred.executions[2]!;

    for (const execution of supersededExecutions) {
      execution.resolve(computePivotOutput(execution.input));
    }
    replannedExecution.resolve(computePivotOutput(replannedExecution.input));

    await vi.waitFor(() => {
      expect(fixture.engine.getPivotSource(pivotTable.sourceId)?.revision)
        .toBe(2);
    });
    expect(fixture.engine.getPivotTable(duplicated.pivotTable.id)).toBeUndefined();
    const survivingState = fixture.engine.getPivotTableResultState(pivotTable.id);
    expect(survivingState?.sourceRevision).toBe(2);
    expect(grandTotal(survivingState)).toBe(55);
  });

  it("invalidates an automatic source through formula dependencies", async () => {
    const deferred = createDeferredExecutor();
    const fixture = createPivotFixture(deferred.executor);
    const pivotTable = fixture.engine.getPivotTable(fixture.pivotTableId)!;
    fixture.engine.setCellInput(fixture.sheetId, 0, 3, "20");
    fixture.engine.setCellInput(fixture.sheetId, 1, 1, "=D1");
    expect(fixture.engine.refreshAllPivotTables()).toMatchObject({ ok: true });
    fixture.engine.setPivotSourceRefreshPolicy(
      pivotTable.sourceId,
      "onSourceChange",
    );
    await Promise.resolve();
    await Promise.resolve();
    expect(deferred.executions).toHaveLength(0);

    fixture.engine.writeCells([{
      kind: "input",
      sheetId: fixture.sheetId,
      row: 0,
      col: 3,
      input: "25",
    }]);
    await vi.waitFor(() => expect(deferred.executions).toHaveLength(1));
    const execution = deferred.executions[0]!;
    execution.resolve(computePivotOutput(execution.input));
    await vi.waitFor(() => {
      expect(fixture.engine.getPivotTable(pivotTable.id)?.resultRevision)
        .toBe(pivotTable.resultRevision + 2);
    });
  });

  it("starts the executor before date grouping materialization", async () => {
    const deferred = createDeferredExecutor();
    const engine = new SpreadsheetEngine({
      persistence: null,
      rows: 40,
      cols: 12,
      includeDefaultFormulaFunctionPacks: false,
      pivotComputationExecutor: deferred.executor,
    });
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.setCellInput(sheetId, 0, 0, "Date");
    engine.setCellInput(sheetId, 0, 1, "Sales");
    [
      [buildDateSerial(2025, 1, 5), 20],
      [buildDateSerial(2025, 3, 15), 30],
    ].forEach(([date, sales], index) => {
      engine.setCellInput(sheetId, index + 1, 0, String(date));
      engine.setCellInput(sheetId, index + 1, 1, String(sales));
    });
    engine.formatCells(sheetId, [
      { row: 1, col: 0 },
      { row: 2, col: 0 },
    ], { displayFormat: "yyyy-mm-dd" });

    const sourceId = "async-date-source";
    engine.addPivotSource(createPivotRangeSource({
      id: sourceId,
      sheetId,
      range: {
        start: { row: 0, col: 0 },
        end: { row: 2, col: 1 },
      },
    }));
    const dateFieldId = `${sourceId}:field:1`;
    const created = engine.createPivotTable({
      sourceId,
      sheetId,
      anchor: { row: 8, col: 0 },
      definition: {
        rowFieldIds: [dateFieldId],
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
    if (!created.ok) throw new Error("Expected date PivotTable fixture.");

    const task = engine.updatePivotTableDefinitionAsync(
      created.pivotTable.id,
      {
        ...created.pivotTable.definition,
        dateGroupings: [{
          fieldId: dateFieldId,
          levels: ["year", "month"],
        }],
      },
    );

    expect(deferred.executions).toHaveLength(1);
    const execution = deferred.executions[0]!;
    expect(execution.input.definition.rowFieldIds).toEqual([dateFieldId]);
    expect(execution.input.fields.map((field) => field.id)).toEqual([
      dateFieldId,
      `${sourceId}:field:2`,
    ]);
    expect(Object.keys(execution.input.records[0] ?? {})).not.toContain(
      `${dateFieldId}:date-group:year`,
    );

    const output = computePivotOutput(execution.input);
    expect(output.definition.rowFieldIds).toEqual([
      `${dateFieldId}:date-group:year`,
      `${dateFieldId}:date-group:month`,
    ]);
    expect(output.sourceMembers.map((member) => member.fieldId)).toEqual([
      dateFieldId,
      dateFieldId,
      `${sourceId}:field:2`,
      `${sourceId}:field:2`,
      `${dateFieldId}:date-group:year`,
      `${dateFieldId}:date-group:month`,
      `${dateFieldId}:date-group:month`,
    ]);
    execution.resolve(output);
    await expect(task.result).resolves.toMatchObject({ ok: true });
  });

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
    execution.resolve(computePivotOutput(execution.input));
    const updated = await task.result;

    expect(updated.ok).toBe(true);
    expect(
      fixture.engine.getPivotTable(fixture.pivotTableId)?.definition
        .grandTotalMode,
    ).toBe("off");
    expect(fixture.engine.getPivotTable(fixture.pivotTableId)?.resultRevision)
      .toBe(before.resultRevision + 1);
  });

  it("commits independent PivotTable computations despite unrelated revisions", async () => {
    const deferred = createDeferredExecutor();
    const fixture = createPivotFixture(deferred.executor);
    const first = fixture.engine.getPivotTable(fixture.pivotTableId)!;
    const secondCreated = fixture.engine.createPivotTable({
      sourceId: first.sourceId,
      sheetId: fixture.sheetId,
      anchor: { row: 8, col: 5 },
      definition: first.definition,
    });
    if (!secondCreated.ok) {
      throw new Error("Expected independent PivotTable fixture creation.");
    }

    const firstTask = fixture.engine.updatePivotTableDefinitionAsync(
      first.id,
      { ...first.definition, grandTotalMode: "off" },
    );
    const secondTask = fixture.engine.updatePivotTableDefinitionAsync(
      secondCreated.pivotTable.id,
      {
        ...secondCreated.pivotTable.definition,
        reportLayout: "tabular",
      },
    );
    expect(deferred.executions).toHaveLength(2);

    deferred.executions[0]!.resolve(
      computePivotOutput(deferred.executions[0]!.input),
    );
    await expect(firstTask.result).resolves.toMatchObject({ ok: true });
    deferred.executions[1]!.resolve(
      computePivotOutput(deferred.executions[1]!.input),
    );
    await expect(secondTask.result).resolves.toMatchObject({ ok: true });

    expect(fixture.engine.getPivotTable(first.id)?.definition.grandTotalMode)
      .toBe("off");
    expect(
      fixture.engine.getPivotTable(secondCreated.pivotTable.id)
        ?.definition.reportLayout,
    ).toBe("tabular");
  });

  it("publishes only one of two concurrent refreshes for the same shared source", async () => {
    const deferred = createDeferredExecutor();
    const fixture = createPivotFixture(deferred.executor);
    const first = fixture.engine.getPivotTable(fixture.pivotTableId)!;
    const secondCreated = fixture.engine.createPivotTable({
      sourceId: first.sourceId,
      sheetId: fixture.sheetId,
      anchor: { row: 8, col: 5 },
      definition: first.definition,
    });
    if (!secondCreated.ok) {
      throw new Error("Expected independent PivotTable fixture creation.");
    }

    const firstTask = fixture.engine.refreshPivotTableAsync(first.id);
    const secondTask = fixture.engine.refreshPivotTableAsync(
      secondCreated.pivotTable.id,
    );
    expect(deferred.executions).toHaveLength(4);

    deferred.executions[0]!.resolve(
      computePivotOutput(deferred.executions[0]!.input),
    );
    deferred.executions[1]!.resolve(
      computePivotOutput(deferred.executions[1]!.input),
    );
    await expect(firstTask.result).resolves.toMatchObject({ ok: true });

    deferred.executions[2]!.resolve(
      computePivotOutput(deferred.executions[2]!.input),
    );
    deferred.executions[3]!.resolve(
      computePivotOutput(deferred.executions[3]!.input),
    );
    await expect(secondTask.result).resolves.toMatchObject({
      ok: false,
      error: { code: "staleComputation" },
    });
    expect(fixture.engine.getPivotSource(first.sourceId)?.revision).toBe(2);
    expect(fixture.engine.getPivotTable(first.id)?.resultRevision).toBe(2);
    expect(fixture.engine.getPivotTable(secondCreated.pivotTable.id)?.resultRevision)
      .toBe(2);
  });

  it("keeps definition computations on the published cache while live cells change", async () => {
    const deferred = createDeferredExecutor();
    const fixture = createPivotFixture(deferred.executor);
    const before = fixture.engine.getPivotTable(fixture.pivotTableId)!;
    const sourceRevision = fixture.engine
      .getPivotTableResultState(fixture.pivotTableId)?.sourceRevision;
    const task = fixture.engine.updatePivotTableDefinitionAsync(
      fixture.pivotTableId,
      {
        ...before.definition,
        grandTotalMode: "off",
      },
    );

    fixture.engine.setCellInput(fixture.sheetId, 1, 1, "25");
    const execution = deferred.executions[0]!;
    execution.resolve(computePivotOutput(execution.input));
    const result = await task.result;

    expect(result).toMatchObject({
      ok: true,
      pivotTable: {
        resultRevision: before.resultRevision + 1,
        definition: { grandTotalMode: "off" },
      },
      resultState: { sourceRevision },
    });
    expect(grandTotal(fixture.engine.getPivotTableResultState(fixture.pivotTableId)))
      .toBe(50);
  });

  it("rejects a result computed under a stale workbook locale", async () => {
    const deferred = createDeferredExecutor();
    const fixture = createPivotFixture(deferred.executor);
    fixture.engine.setSettings({ locale: "en-US" });
    const before = fixture.engine.getPivotTable(fixture.pivotTableId)!;
    const task = fixture.engine.updatePivotTableDefinitionAsync(
      fixture.pivotTableId,
      { ...before.definition, grandTotalMode: "off" },
    );

    const execution = deferred.executions[0]!;
    expect(execution.input.locale).toBe("en-US");
    fixture.engine.setSettings({ locale: "fr-FR" });
    execution.resolve(computePivotOutput(execution.input));

    await expect(task.result).resolves.toMatchObject({
      ok: false,
      error: { code: "staleComputation" },
    });
    expect(fixture.engine.getPivotTable(fixture.pivotTableId)).toEqual(before);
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
    execution.resolve(computePivotOutput(execution.input));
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

  it("reuses a cached immutable source across worker transport requests", () => {
    const input: ComputePivotResultInput = {
      fields: [
        { id: "group", name: "Group" },
        { id: "value", name: "Value" },
      ],
      records: [
        { group: "A", value: numberBackend.fromNumber(1) },
        { group: "B", value: numberBackend.fromNumber(2) },
      ],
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
    const datasetCache: PivotComputationTransportDatasetCache = new Map();
    const firstResponse = executePivotComputationTransportRequest(
      createPivotComputationTransportRequest(input, {
        datasetId: "source-1",
      }),
      datasetCache,
    );
    const cachedSourceMembers = datasetCache.get("source-1")?.sourceMembers;

    expect(firstResponse.ok).toBe(true);
    expect(cachedSourceMembers).toBeDefined();
    const firstOutput = restorePivotComputationTransportOutput(firstResponse);

    const reusedRequest = createPivotComputationTransportRequest({
      ...input,
      definition: {
        ...input.definition,
        rowFieldIds: [],
      },
    }, {
      datasetId: "source-1",
      includeDataset: false,
      reuseDatasetOutput: true,
    });
    expect(reusedRequest.payload).not.toHaveProperty("fields");
    expect(reusedRequest.payload).not.toHaveProperty("records");

    const reusedResponse = executePivotComputationTransportRequest(
      reusedRequest,
      datasetCache,
    );
    expect(reusedResponse.ok).toBe(true);
    expect(reusedResponse).toMatchObject({ datasetOutputOmitted: true });
    expect(datasetCache.get("source-1")?.sourceMembers)
      .toBe(cachedSourceMembers);
    expect(restorePivotComputationTransportOutput(reusedResponse, {
      fields: firstOutput.fields,
      sourceMembers: firstOutput.sourceMembers,
    }).result.rowTree).toHaveLength(0);
  });

  it("rejects a worker transport request for an evicted dataset", () => {
    const request = createPivotComputationTransportRequest({
      fields: [{ id: "group", name: "Group" }],
      records: [{ group: "A" }],
      definition: {
        rowFieldIds: ["group"],
        columnFieldIds: [],
        filters: [],
        measures: [],
      },
    }, {
      datasetId: "evicted-source",
      includeDataset: false,
    });

    const response = executePivotComputationTransportRequest(
      request,
      new Map(),
    );
    expect(response).toMatchObject({
      ok: false,
      error: {
        name: "Error",
        message: expect.stringContaining("is not cached"),
      },
    });
  });
});
