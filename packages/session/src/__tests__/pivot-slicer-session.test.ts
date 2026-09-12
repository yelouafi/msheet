import { describe, expect, it, vi } from "vitest";
import {
  computePivotOutput,
  createPivotRangeSource,
  type ComputePivotResultInput,
  type PivotComputationExecution,
  type PivotComputationExecutor,
  type PivotComputationOutput,
} from "@msheet/pivot";
import {
  SpreadsheetEngine,
} from "@msheet/workbook";
import { SpreadsheetSession } from "../SpreadsheetSession";

function createFixture(pivotComputationExecutor?: PivotComputationExecutor) {
  const engine = new SpreadsheetEngine({
    cols: 12,
    persistence: null,
    rows: 30,
    pivotComputationExecutor,
  });
  const session = new SpreadsheetSession(engine);
  const sheetId = session.getState().activeSheetId;
  [
    ["Region", "Product", "Sales"],
    ["East", "Apples", "10"],
    ["East", "Pears", "20"],
    ["West", "Apples", "5"],
  ].forEach((values, row) => {
    values.forEach((value, col) => engine.setCellInput(sheetId, row, col, value));
  });
  const sourceId = "session-slicer-source";
  engine.addPivotSource(createPivotRangeSource({
    id: sourceId,
    sheetId,
    range: {
      start: { row: 0, col: 0 },
      end: { row: 3, col: 2 },
    },
  }));
  const created = engine.createPivotTable({
    sourceId,
    sheetId,
    anchor: { row: 8, col: 0 },
    definition: {
      rowFieldIds: [`${sourceId}:field:2`],
      columnFieldIds: [],
      filters: [],
      measures: [{
        id: "sales-sum",
        sourceFieldId: `${sourceId}:field:3`,
        caption: "Sum of Sales",
        summarizeBy: "sum",
      }],
    },
  });
  if (!created.ok) throw new Error("Expected PivotTable creation to succeed.");
  session.selection.setActiveCell({ row: 8, col: 0 });
  return {
    engine,
    pivotTableId: created.pivotTable.id,
    regionFieldId: `${sourceId}:field:1`,
    session,
    sheetId,
    sourceId,
  };
}

describe("Pivot slicer session", () => {
  it("exposes insert and selection command descriptors with undoable dispatch", () => {
    const { engine, pivotTableId, regionFieldId, session } = createFixture();
    const insert = session.sheetObjects.getPivotSlicerInsertReadModel();
    expect(insert).toMatchObject({
      pivotTableId,
      pivotTableName: "PivotTable1",
      fields: [
        { id: regionFieldId, name: "Region", kind: "text" },
        { name: "Product", kind: "text" },
        { name: "Sales", kind: "number" },
      ],
    });
    const createCommand = insert?.fields.find(
      (field) => field.id === regionFieldId,
    )?.command;
    expect(createCommand).toEqual({
      kind: "createPivotSlicer",
      pivotTableId,
      fieldId: regionFieldId,
      preferredCell: { row: 8, col: 2 },
    });
    expect(session.sheetObjects.dispatchCommand(createCommand)).toBe(true);

    const slicer = session.sheetObjects.getPivotSlicerReadModel();
    expect(slicer).toMatchObject({
      fieldId: regionFieldId,
      fieldName: "Region",
      isActive: false,
      connections: [{
        pivotTableId,
        pivotTableName: "PivotTable1",
      }],
      members: [
        { key: "string:4:East", label: "East", count: 2, isSelected: true },
        { key: "string:4:West", label: "West", count: 1, isSelected: true },
      ],
    });
    if (!slicer) throw new Error("Expected a selected slicer read model.");
    expect(slicer.members[0]?.toggleCommand).toEqual({
      kind: "setPivotSlicerSelection",
      objectId: slicer.objectId,
      selectedMemberKeys: ["string:4:West"],
    });
    session.sheetObjects.selectObject(null);
    expect(session.sheetObjects.getPivotSlicerReadModel()).toBeNull();
    expect(session.sheetObjects.getPivotSlicerReadModel(slicer.objectId))
      .toMatchObject({ objectId: slicer.objectId, fieldName: "Region" });
    session.sheetObjects.selectObject(slicer.objectId);

    expect(session.sheetObjects.dispatchCommand({
      ...slicer.applyCommand,
      selectedMemberKeys: ["string:4:West"],
    })).toBe(true);
    expect(session.sheetObjects.getPivotSlicerReadModel()).toMatchObject({
      isActive: true,
      selectedMemberKeys: ["string:4:West"],
      members: [
        { key: "string:4:East", isSelected: false },
        { key: "string:4:West", isSelected: true },
      ],
    });
    expect(engine.getPivotTable(pivotTableId)?.definition.filters)
      .toEqual([expect.objectContaining({
        kind: "slicerItems",
        items: ["West"],
      })]);

    session.undo();
    expect(session.sheetObjects.getPivotSlicerReadModel()).toMatchObject({
      isActive: false,
    });
    expect(engine.getPivotTable(pivotTableId)?.definition.filters).toEqual([]);

    session.redo();
    expect(session.sheetObjects.getPivotSlicerReadModel()).toMatchObject({
      isActive: true,
      selectedMemberKeys: ["string:4:West"],
    });
  });

  it("formats slicer members with their source display format", () => {
    const {
      engine,
      pivotTableId,
      session,
      sheetId,
      sourceId,
    } = createFixture();
    engine.setCellInput(sheetId, 1, 2, "1234.5");
    engine.formatCells(sheetId, [
      { row: 1, col: 2 },
      { row: 2, col: 2 },
      { row: 3, col: 2 },
    ], { displayFormat: "\"$\"#,##0.00" });
    expect(engine.refreshPivotTable(pivotTableId).ok).toBe(true);
    expect(session.sheetObjects.dispatchCommand({
      fieldId: `${sourceId}:field:3`,
      kind: "createPivotSlicer",
      pivotTableId,
    })).toBe(true);

    expect(session.sheetObjects.getPivotSlicerReadModel()?.members)
      .toEqual(expect.arrayContaining([
        expect.objectContaining({ label: "$1,234.50" }),
      ]));
  });

  it("exposes pending and worker errors through async command results", async () => {
    type TestExecution = {
      input: ComputePivotResultInput;
      reject(error: unknown): void;
      resolve(result: PivotComputationOutput): void;
    };
    let execution: TestExecution | null = null;
    const getExecution = (): TestExecution => {
      if (!execution) throw new Error("Expected deferred execution.");
      return execution;
    };
    const executor: PivotComputationExecutor = {
      execute(input): PivotComputationExecution {
        let resolve!: (result: PivotComputationOutput) => void;
        let reject!: (error: unknown) => void;
        const result = new Promise<PivotComputationOutput>((onResolve, onReject) => {
          resolve = onResolve;
          reject = onReject;
        });
        execution = { input, reject, resolve };
        return { cancel() {}, result };
      },
    };
    const { pivotTableId, regionFieldId, session } = createFixture(executor);
    expect(session.sheetObjects.dispatchCommand({
      fieldId: regionFieldId,
      kind: "createPivotSlicer",
      pivotTableId,
    })).toBe(true);
    const slicer = session.sheetObjects.getPivotSlicerReadModel();
    if (!slicer) throw new Error("Expected slicer read model.");

    const pending = session.sheetObjects.dispatchCommandAsync({
      ...slicer.applyCommand,
      selectedMemberKeys: ["string:4:East"],
    });
    expect(session.sheetObjects.getPivotSlicerReadModel()?.isBusy).toBe(true);
    getExecution().reject(new Error("Worker unavailable."));
    await expect(pending).resolves.toMatchObject({
      ok: false,
      code: "mutationFailed",
      error: { code: "computation" },
    });
    expect(session.sheetObjects.getPivotSlicerReadModel()).toMatchObject({
      isBusy: false,
      isActive: false,
      lastError: { code: "computation" },
    });

    const retry = session.sheetObjects.dispatchCommandAsync({
      ...slicer.applyCommand,
      selectedMemberKeys: ["string:4:East"],
    });
    const retryExecution = getExecution();
    retryExecution.resolve(computePivotOutput(retryExecution.input));
    await expect(retry).resolves.toEqual({ ok: true, changed: true });
    expect(session.sheetObjects.getPivotSlicerReadModel()).toMatchObject({
      isBusy: false,
      isActive: true,
    });
    expect(session.sheetObjects.getPivotSlicerReadModel()?.lastError)
      .toBeUndefined();
  });

  it("retains stale computation errors on the initiating slicer", async () => {
    type TestExecution = {
      input: ComputePivotResultInput;
      resolve(result: PivotComputationOutput): void;
    };
    let execution: TestExecution | null = null;
    const getExecution = (): TestExecution => {
      if (!execution) throw new Error("Expected deferred execution.");
      return execution;
    };
    const executor: PivotComputationExecutor = {
      execute(input): PivotComputationExecution {
        let resolve!: (result: PivotComputationOutput) => void;
        const result = new Promise<PivotComputationOutput>((onResolve) => {
          resolve = onResolve;
        });
        execution = { input, resolve };
        return { cancel() {}, result };
      },
    };
    const { pivotTableId, regionFieldId, session, engine } = createFixture(executor);
    expect(session.sheetObjects.dispatchCommand({
      fieldId: regionFieldId,
      kind: "createPivotSlicer",
      pivotTableId,
    })).toBe(true);
    const slicer = session.sheetObjects.getPivotSlicerReadModel();
    if (!slicer) throw new Error("Expected slicer read model.");

    const pending = session.sheetObjects.dispatchCommandAsync({
      ...slicer.applyCommand,
      selectedMemberKeys: ["string:4:East"],
    });
    engine.setSettings({ locale: "fr-FR" });
    const currentExecution = getExecution();
    currentExecution.resolve(computePivotOutput(currentExecution.input));

    await expect(pending).resolves.toMatchObject({
      ok: false,
      code: "mutationFailed",
      error: { code: "staleComputation" },
    });
    expect(engine.getPivotTableResultState(pivotTableId)?.lastRefreshError)
      .toBeUndefined();
    expect(session.sheetObjects.getPivotSlicerReadModel()).toMatchObject({
      isBusy: false,
      lastError: { code: "staleComputation" },
    });
  });

  it("serializes slicer mutations that share a PivotTable", async () => {
    type TestExecution = {
      input: ComputePivotResultInput;
      resolve(result: PivotComputationOutput): void;
    };
    const executions: TestExecution[] = [];
    const executor: PivotComputationExecutor = {
      execute(input): PivotComputationExecution {
        let resolve!: (result: PivotComputationOutput) => void;
        const result = new Promise<PivotComputationOutput>((onResolve) => {
          resolve = onResolve;
        });
        executions.push({ input, resolve });
        return { cancel() {}, result };
      },
    };
    const {
      engine,
      pivotTableId,
      regionFieldId,
      session,
      sourceId,
    } = createFixture(executor);
    expect(session.sheetObjects.dispatchCommand({
      fieldId: regionFieldId,
      kind: "createPivotSlicer",
      pivotTableId,
    })).toBe(true);
    const regionSlicer = session.sheetObjects.getPivotSlicerReadModel();
    if (!regionSlicer) throw new Error("Expected Region slicer.");
    expect(session.sheetObjects.dispatchCommand({
      fieldId: `${sourceId}:field:2`,
      kind: "createPivotSlicer",
      pivotTableId,
    })).toBe(true);
    const productSlicer = session.sheetObjects.getPivotSlicerReadModel();
    if (!productSlicer) throw new Error("Expected Product slicer.");

    const first = session.sheetObjects.dispatchCommandAsync({
      ...regionSlicer.applyCommand,
      selectedMemberKeys: ["string:4:East"],
    });
    expect(executions).toHaveLength(1);
    expect(session.sheetObjects.getPivotSlicerReadModel(productSlicer.objectId))
      .toMatchObject({ isBusy: true });

    const second = session.sheetObjects.dispatchCommandAsync({
      ...productSlicer.applyCommand,
      selectedMemberKeys: ["string:6:Apples"],
    });
    expect(executions).toHaveLength(1);

    executions[0]!.resolve(computePivotOutput(executions[0]!.input));
    await expect(first).resolves.toEqual({ ok: true, changed: true });
    await Promise.resolve();
    expect(executions).toHaveLength(2);
    executions[1]!.resolve(computePivotOutput(executions[1]!.input));
    await expect(second).resolves.toEqual({ ok: true, changed: true });

    expect(engine.getPivotTable(pivotTableId)?.definition.filters).toEqual([
      expect.objectContaining({
        kind: "slicerItems",
        slicerId: regionSlicer.objectId,
        items: ["East"],
      }),
      expect.objectContaining({
        kind: "slicerItems",
        slicerId: productSlicer.objectId,
        items: ["Apples"],
      }),
    ]);
    expect(session.sheetObjects.getPivotSlicerReadModel(regionSlicer.objectId))
      .toMatchObject({ isBusy: false });
    expect(session.sheetObjects.getPivotSlicerReadModel(productSlicer.objectId))
      .toMatchObject({ isBusy: false });
  });

  it("queues slicer mutations behind explicit PivotTable refreshes", async () => {
    type TestExecution = {
      input: ComputePivotResultInput;
      resolve(result: PivotComputationOutput): void;
    };
    const executions: TestExecution[] = [];
    const executor: PivotComputationExecutor = {
      execute(input): PivotComputationExecution {
        let resolve!: (result: PivotComputationOutput) => void;
        const result = new Promise<PivotComputationOutput>((onResolve) => {
          resolve = onResolve;
        });
        executions.push({ input, resolve });
        return { cancel() {}, result };
      },
    };
    const { engine, pivotTableId, regionFieldId, session } = createFixture(executor);
    expect(session.sheetObjects.dispatchCommand({
      fieldId: regionFieldId,
      kind: "createPivotSlicer",
      pivotTableId,
    })).toBe(true);
    const slicer = session.sheetObjects.getPivotSlicerReadModel();
    if (!slicer) throw new Error("Expected slicer read model.");

    const refresh = session.pivotTables.dispatchCommandAsync({
      kind: "refreshPivotTable",
      pivotTableId,
    });
    await vi.waitFor(() => expect(executions).toHaveLength(1));
    expect(session.sheetObjects.getPivotSlicerReadModel()).toMatchObject({
      isBusy: true,
    });

    const mutation = session.sheetObjects.dispatchCommandAsync({
      ...slicer.applyCommand,
      selectedMemberKeys: ["string:4:East"],
    });
    expect(executions).toHaveLength(1);

    executions[0]!.resolve(computePivotOutput(executions[0]!.input));
    await expect(refresh).resolves.toMatchObject({ ok: true, changed: true });
    await vi.waitFor(() => expect(executions).toHaveLength(2));

    executions[1]!.resolve(computePivotOutput(executions[1]!.input));
    await expect(mutation).resolves.toEqual({ ok: true, changed: true });
    expect(engine.getPivotTable(pivotTableId)?.definition.filters).toEqual([
      expect.objectContaining({
        kind: "slicerItems",
        slicerId: slicer.objectId,
        items: ["East"],
      }),
    ]);
    expect(session.sheetObjects.getPivotSlicerReadModel()).toMatchObject({
      isBusy: false,
    });
    expect(session.sheetObjects.getPivotSlicerReadModel()?.lastError)
      .toBeUndefined();
  });

  it("locks sibling PivotTables during a shared-source refresh", async () => {
    type TestExecution = {
      input: ComputePivotResultInput;
      resolve(result: PivotComputationOutput): void;
    };
    const executions: TestExecution[] = [];
    const executor: PivotComputationExecutor = {
      execute(input): PivotComputationExecution {
        let resolve!: (result: PivotComputationOutput) => void;
        const result = new Promise<PivotComputationOutput>((onResolve) => {
          resolve = onResolve;
        });
        executions.push({ input, resolve });
        return { cancel() {}, result };
      },
    };
    const {
      engine,
      pivotTableId,
      regionFieldId,
      session,
      sheetId,
      sourceId,
    } = createFixture(executor);
    const firstPivotTable = engine.getPivotTable(pivotTableId);
    if (!firstPivotTable) throw new Error("Expected first PivotTable.");
    const second = engine.createPivotTable({
      sourceId,
      sheetId,
      anchor: { row: 16, col: 0 },
      definition: firstPivotTable.definition,
    });
    if (!second.ok) throw new Error("Expected second PivotTable creation.");
    expect(session.sheetObjects.dispatchCommand({
      fieldId: regionFieldId,
      kind: "createPivotSlicer",
      pivotTableId: second.pivotTable.id,
    })).toBe(true);
    const slicer = session.sheetObjects.getPivotSlicerReadModel();
    if (!slicer) throw new Error("Expected sibling PivotTable slicer.");

    const refresh = session.pivotTables.dispatchCommandAsync({
      kind: "refreshPivotTable",
      pivotTableId,
    });
    await vi.waitFor(() => expect(executions).toHaveLength(2));
    expect(session.sheetObjects.getPivotSlicerReadModel()).toMatchObject({
      isBusy: true,
    });

    const mutation = session.sheetObjects.dispatchCommandAsync({
      ...slicer.applyCommand,
      selectedMemberKeys: ["string:4:West"],
    });
    expect(executions).toHaveLength(2);

    executions.slice(0, 2).forEach((execution) => {
      execution.resolve(computePivotOutput(execution.input));
    });
    await expect(refresh).resolves.toMatchObject({ ok: true, changed: true });
    await vi.waitFor(() => expect(executions).toHaveLength(3));

    executions[2]!.resolve(computePivotOutput(executions[2]!.input));
    await expect(mutation).resolves.toEqual({ ok: true, changed: true });
    expect(
      engine.getPivotTable(second.pivotTable.id)?.definition.filters,
    ).toEqual([
      expect.objectContaining({
        kind: "slicerItems",
        slicerId: slicer.objectId,
        items: ["West"],
      }),
    ]);
    expect(session.sheetObjects.getPivotSlicerReadModel()).toMatchObject({
      isBusy: false,
    });
    expect(session.sheetObjects.getPivotSlicerReadModel()?.lastError)
      .toBeUndefined();
  });

  it("does not publish a slicer filter after undo removes its object", async () => {
    type TestExecution = {
      input: ComputePivotResultInput;
      resolve(result: PivotComputationOutput): void;
    };
    let execution: TestExecution | null = null;
    const executor: PivotComputationExecutor = {
      execute(input): PivotComputationExecution {
        let resolve!: (result: PivotComputationOutput) => void;
        const result = new Promise<PivotComputationOutput>((onResolve) => {
          resolve = onResolve;
        });
        execution = { input, resolve };
        return { cancel() {}, result };
      },
    };
    const { engine, pivotTableId, regionFieldId, session } = createFixture(executor);
    expect(session.sheetObjects.dispatchCommand({
      fieldId: regionFieldId,
      kind: "createPivotSlicer",
      pivotTableId,
    })).toBe(true);
    const slicer = session.sheetObjects.getPivotSlicerReadModel();
    if (!slicer) throw new Error("Expected slicer read model.");

    const pending = session.sheetObjects.dispatchCommandAsync({
      ...slicer.applyCommand,
      selectedMemberKeys: ["string:4:East"],
    });
    session.undo();
    const currentExecution = execution as TestExecution | null;
    if (!currentExecution) throw new Error("Expected deferred execution.");
    currentExecution.resolve(computePivotOutput(currentExecution.input));

    await expect(pending).resolves.toMatchObject({
      ok: false,
      code: "mutationFailed",
      error: { code: "staleComputation" },
    });
    expect(engine.getSheetObject(slicer.objectId)).toBeUndefined();
    expect(engine.getPivotTable(pivotTableId)?.definition.filters).toEqual([]);
  });

  it("does not attribute unrelated PivotTable refresh status to a slicer", async () => {
    type TestExecution = {
      reject(error: unknown): void;
    };
    let execution: TestExecution | null = null;
    const getExecution = (): TestExecution => {
      if (!execution) throw new Error("Expected deferred execution.");
      return execution;
    };
    const executor: PivotComputationExecutor = {
      execute(): PivotComputationExecution {
        let reject!: (error: unknown) => void;
        const result = new Promise<PivotComputationOutput>((_resolve, onReject) => {
          reject = onReject;
        });
        execution = { reject };
        return { cancel() {}, result };
      },
    };
    const { pivotTableId, regionFieldId, session, engine } = createFixture(executor);
    expect(session.sheetObjects.dispatchCommand({
      fieldId: regionFieldId,
      kind: "createPivotSlicer",
      pivotTableId,
    })).toBe(true);

    const refresh = engine.refreshPivotTableAsync(pivotTableId);
    expect(session.sheetObjects.getPivotSlicerReadModel()).toMatchObject({
      isBusy: false,
    });
    getExecution().reject(new Error("Unrelated refresh failed."));
    await expect(refresh.result).resolves.toMatchObject({
      ok: false,
      error: { code: "computation" },
    });
    expect(session.sheetObjects.getPivotSlicerReadModel()?.lastError)
      .toBeUndefined();
  });

  it("exposes compatible connection toggles and dispatches them with history", () => {
    const {
      engine,
      pivotTableId,
      regionFieldId,
      session,
      sheetId,
      sourceId,
    } = createFixture();
    const second = engine.createPivotTable({
      sourceId,
      sheetId,
      anchor: { row: 16, col: 0 },
      definition: {
        rowFieldIds: [`${sourceId}:field:2`],
        columnFieldIds: [],
        filters: [],
        measures: [{
          id: "second-sales-sum",
          sourceFieldId: `${sourceId}:field:3`,
          caption: "Sum of Sales",
          summarizeBy: "sum",
        }],
      },
    });
    if (!second.ok) throw new Error("Expected second PivotTable creation.");
    const otherSourceId = "session-incompatible-slicer-source";
    engine.addPivotSource(createPivotRangeSource({
      id: otherSourceId,
      sheetId,
      range: {
        start: { row: 0, col: 0 },
        end: { row: 3, col: 2 },
      },
    }));
    const incompatible = engine.createPivotTable({
      sourceId: otherSourceId,
      sheetId,
      anchor: { row: 22, col: 0 },
      definition: {
        rowFieldIds: [`${otherSourceId}:field:2`],
        columnFieldIds: [],
        filters: [],
        measures: [{
          id: "incompatible-sales-sum",
          sourceFieldId: `${otherSourceId}:field:3`,
          caption: "Sum of Sales",
          summarizeBy: "sum",
        }],
      },
    });
    if (!incompatible.ok) throw new Error("Expected incompatible PivotTable creation.");
    expect(session.sheetObjects.dispatchCommand({
      kind: "createPivotSlicer",
      pivotTableId,
      fieldId: regionFieldId,
    })).toBe(true);

    let readModel = session.sheetObjects.getPivotSlicerReadModel();
    expect(readModel?.connectionOptions).toEqual([
      {
        isCompatible: true,
        isConnected: true,
        pivotTableId,
        pivotTableName: "PivotTable1",
      },
      {
        isCompatible: true,
        isConnected: false,
        pivotTableId: second.pivotTable.id,
        pivotTableName: "PivotTable2",
        toggleCommand: {
          kind: "setPivotSlicerConnections",
          objectId: readModel?.objectId,
          pivotTableIds: [pivotTableId, second.pivotTable.id],
        },
      },
      {
        isCompatible: false,
        isConnected: false,
        pivotTableId: incompatible.pivotTable.id,
        pivotTableName: "PivotTable3",
      },
    ]);
    const connectSecond = readModel?.connectionOptions.find(
      (option) => option.pivotTableId === second.pivotTable.id,
    )?.toggleCommand;
    expect(session.sheetObjects.dispatchCommand(connectSecond)).toBe(true);

    readModel = session.sheetObjects.getPivotSlicerReadModel();
    expect(readModel?.connections).toEqual([
      { pivotTableId, pivotTableName: "PivotTable1" },
      { pivotTableId: second.pivotTable.id, pivotTableName: "PivotTable2" },
    ]);
    expect(session.sheetObjects.dispatchCommand({
      ...readModel!.applyCommand,
      selectedMemberKeys: ["string:4:West"],
    })).toBe(true);
    expect(engine.getPivotTable(pivotTableId)?.definition.filters)
      .toEqual([expect.objectContaining({ kind: "slicerItems", items: ["West"] })]);
    expect(engine.getPivotTable(second.pivotTable.id)?.definition.filters)
      .toEqual([expect.objectContaining({ kind: "slicerItems", items: ["West"] })]);

    readModel = session.sheetObjects.getPivotSlicerReadModel();
    const disconnectFirst = readModel?.connectionOptions.find(
      (option) => option.pivotTableId === pivotTableId,
    )?.toggleCommand;
    expect(session.sheetObjects.dispatchCommand(disconnectFirst)).toBe(true);
    expect(engine.getPivotTable(pivotTableId)?.definition.filters).toEqual([]);
    expect(session.sheetObjects.getPivotSlicerReadModel()?.connections).toEqual([
      { pivotTableId: second.pivotTable.id, pivotTableName: "PivotTable2" },
    ]);

    session.undo();
    expect(session.sheetObjects.getPivotSlicerReadModel()?.connections).toHaveLength(2);
    expect(engine.getPivotTable(pivotTableId)?.definition.filters)
      .toEqual([expect.objectContaining({ kind: "slicerItems", items: ["West"] })]);

    session.redo();
    expect(session.sheetObjects.getPivotSlicerReadModel()?.connections).toEqual([
      { pivotTableId: second.pivotTable.id, pivotTableName: "PivotTable2" },
    ]);
  });
});
