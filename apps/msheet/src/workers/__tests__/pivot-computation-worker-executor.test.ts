import { numberBackend } from "@msheet/core/numeric";
import {
  executePivotComputationTransportRequest,
  PivotComputationCanceledError,
  PivotAllocationLimitError,
  type ComputePivotResultInput,
  type PivotComputationTransportDatasetCache,
  type PivotComputationTransportRequest,
  type PivotComputationTransportResponse,
} from "@msheet/pivot";
import { afterEach, describe, expect, it, vi } from "vitest";
import {
  createPivotComputationWorkerExecutor,
} from "../pivot-computation-worker-executor";

interface PostedWorkerMessage {
  evictDatasetIds?: readonly string[];
  id: number;
  request: PivotComputationTransportRequest;
}

interface ReturnedWorkerMessage {
  id: number;
  response: PivotComputationTransportResponse;
}

class FakeWorker {
  static instances: FakeWorker[] = [];

  onerror: ((event: ErrorEvent) => void) | null = null;
  onmessageerror: ((event: MessageEvent) => void) | null = null;
  onmessage: ((event: MessageEvent<ReturnedWorkerMessage>) => void) | null =
    null;
  readonly datasetCache: PivotComputationTransportDatasetCache = new Map();
  postedMessage: PostedWorkerMessage | null = null;
  terminated = false;

  constructor() {
    FakeWorker.instances.push(this);
  }

  postMessage(message: PostedWorkerMessage): void {
    this.postedMessage = message;
  }

  terminate(): void {
    this.terminated = true;
  }

  complete(): void {
    if (!this.postedMessage) throw new Error("Expected a posted worker request.");
    for (const datasetId of this.postedMessage.evictDatasetIds ?? []) {
      this.datasetCache.delete(datasetId);
    }
    this.onmessage?.({
      data: {
        id: this.postedMessage.id,
        response: executePivotComputationTransportRequest(
          this.postedMessage.request,
          this.datasetCache,
        ),
      },
    } as MessageEvent<ReturnedWorkerMessage>);
  }
}

class PostMessageFailingWorker extends FakeWorker {
  override postMessage(): void {
    throw new Error("postMessage blocked by browser policy");
  }
}

const input: ComputePivotResultInput = {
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
      sales: numberBackend.fromNumber(10),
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

describe("pivotComputationWorkerExecutor", () => {
  afterEach(() => {
    FakeWorker.instances = [];
    vi.unstubAllGlobals();
  });

  it("disposes active and queued computations without starting replacement workers", async () => {
    vi.stubGlobal("Worker", FakeWorker);
    const executor = createPivotComputationWorkerExecutor(1);
    const first = executor.execute(input), second = executor.execute(input);
    const results = Promise.allSettled([first.result, second.result]);
    executor.dispose(); executor.dispose();
    for (const result of await results) {
      expect(result.status).toBe("rejected");
      if (result.status === "rejected") expect(result.reason).toBeInstanceOf(PivotComputationCanceledError);
    }
    expect(FakeWorker.instances).toHaveLength(1);
    expect(FakeWorker.instances[0].terminated).toBe(true);
    expect(FakeWorker.instances[0].onmessage).toBeNull();
    expect(() => executor.execute(input)).toThrow("disposed");
    executor.prewarm(); await Promise.resolve();
    expect(FakeWorker.instances).toHaveLength(1);
  });

  it("releases idle workers holding cached datasets", async () => {
    vi.stubGlobal("Worker", FakeWorker);
    const executor = createPivotComputationWorkerExecutor(1), computation = executor.execute(input);
    const worker = FakeWorker.instances[0]; worker.complete();
    await computation.result;
    expect(worker.terminated).toBe(false);
    executor.dispose();
    expect(worker.terminated).toBe(true);
    expect(worker.onmessage).toBeNull();
  });

  it("cancels pending synchronous fallback and retains valid allocation accounting", async () => {
    vi.stubGlobal("Worker", PostMessageFailingWorker);
    const executor = createPivotComputationWorkerExecutor(1), computation = executor.execute(input, {allocationLimit: 10000});
    const rejected = expect(computation.result).rejects.toBeInstanceOf(PivotComputationCanceledError);
    executor.dispose(); await rejected;
    expect(Number.isSafeInteger(computation.allocatedCells)).toBe(true);
    expect(computation.allocatedCells).toBeGreaterThanOrEqual(0);
    expect(computation.allocatedCells).toBeLessThanOrEqual(10000);
    expect(FakeWorker.instances).toHaveLength(1);
    expect(FakeWorker.instances.every(worker => worker.terminated)).toBe(true);
  });

  it("accounts worker allocations and enforces a captured limit for queued work", async () => {
    vi.stubGlobal("Worker", FakeWorker);
    const executor = createPivotComputationWorkerExecutor(1);
    const first = executor.execute(input, {allocationLimit: 10_000});
    const options = {allocationLimit: 0};
    const queued = executor.execute(input, options);
    options.allocationLimit = 10_000;
    const worker = FakeWorker.instances[0]!;
    expect(worker.postedMessage?.request.allocationLimit).toBe(10_000);
    worker.complete();
    await first.result;
    expect(first.allocatedCells).toBeGreaterThan(0);
    await Promise.resolve();
    expect(worker.postedMessage?.request.allocationLimit).toBe(0);
    worker.complete();
    await expect(queued.result).rejects.toBeInstanceOf(PivotAllocationLimitError);
    expect(queued.allocatedCells).toBe(0);
    const next = executor.execute(input, {allocationLimit: 10_000});
    worker.complete();
    expect((await next.result).result.rowTree[0]?.value).toBe("East");
    expect(next.allocatedCells).toBeGreaterThan(0);
    expect(FakeWorker.instances).toHaveLength(1);
  });

  it.each(["construction", "post", "message"] as const)("retains the allocation limit through %s fallback", async mode => {
    vi.stubGlobal("Worker", mode === "construction" ? class {constructor() {throw new Error("blocked");}}
      : mode === "post" ? PostMessageFailingWorker : FakeWorker);
    const executor = createPivotComputationWorkerExecutor(1);
    const execution = executor.execute(input, {allocationLimit: 0});
    if (mode === "message") FakeWorker.instances[0]!.onmessageerror?.({data: null} as MessageEvent);
    await expect(execution.result).rejects.toBeInstanceOf(PivotAllocationLimitError);
    expect(execution.allocatedCells).toBe(0);
    const later = executor.execute(input, {allocationLimit: 10_000});
    expect((await later.result).result.rowTree[0]?.value).toBe("East");
    expect(later.allocatedCells).toBeGreaterThan(0);
  });

  it.each([-1, NaN, 10_001, undefined])("rejects invalid worker allocation accounting %s", async allocatedCells => {
    vi.stubGlobal("Worker", FakeWorker);
    const executor = createPivotComputationWorkerExecutor(1);
    const execution = executor.execute(input, {allocationLimit: 10_000});
    const worker = FakeWorker.instances[0]!, request = worker.postedMessage!;
    worker.onmessage?.({data: {id: request.id,
      response: {...executePivotComputationTransportRequest(request.request), allocatedCells}}} as MessageEvent<ReturnedWorkerMessage>);
    await expect(execution.result).rejects.toThrow("allocation accounting");
    expect(worker.terminated).toBe(true);
    const later = executor.execute(input, {allocationLimit: 10_000});
    expect((await later.result).result.rowTree[0]?.value).toBe("East");
    expect(FakeWorker.instances).toHaveLength(1);
  });

  it("prewarms one idle worker with a tiny handshake computation", () => {
    vi.stubGlobal("Worker", FakeWorker);
    const executor = createPivotComputationWorkerExecutor();

    executor.prewarm();
    executor.prewarm();

    expect(FakeWorker.instances).toHaveLength(1);
    expect(FakeWorker.instances[0]?.postedMessage?.id).toBe(0);
    expect(FakeWorker.instances[0]?.postedMessage?.request.payload)
      .toMatchObject({ records: [{ warmup: "ready" }] });
    expect(FakeWorker.instances[0]?.terminated).toBe(false);
    FakeWorker.instances[0]?.complete();
    expect(FakeWorker.instances[0]?.datasetCache.size).toBe(0);
  });

  it("uses the prewarmed worker without consuming another pool slot", async () => {
    vi.stubGlobal("Worker", FakeWorker);
    const executor = createPivotComputationWorkerExecutor(1);
    executor.prewarm();

    const execution = executor.execute(input);
    const worker = FakeWorker.instances[0]!;

    expect(FakeWorker.instances).toHaveLength(1);
    expect(worker.postedMessage?.id).not.toBe(0);
    worker.complete();
    const output = await execution.result;
    expect(output.result.rowTree[0]?.value).toBe("East");
  });

  it("falls back synchronously when posting the prewarm request fails", async () => {
    vi.stubGlobal("Worker", PostMessageFailingWorker);
    const executor = createPivotComputationWorkerExecutor();

    executor.prewarm();
    const execution = executor.execute(input);
    const output = await execution.result;

    expect(output.result.rowTree[0]?.value).toBe("East");
    expect(FakeWorker.instances).toHaveLength(1);
    expect(FakeWorker.instances[0]?.terminated).toBe(true);
  });

  it("falls back when worker construction is blocked during prewarm", async () => {
    const constructor = vi.fn(function () { throw new Error("Worker construction blocked"); });
    vi.stubGlobal("Worker", constructor);
    const executor = createPivotComputationWorkerExecutor();
    expect(() => executor.prewarm()).not.toThrow();
    executor.prewarm();
    const output = await executor.execute(input).result;
    expect(output.result.rowTree[0]?.value).toBe("East");
    expect(constructor).toHaveBeenCalledTimes(1);
  });

  it.each(["onerror", "onmessageerror"] as const)("falls back after worker failure through %s", async event => {
    vi.stubGlobal("Worker", FakeWorker);
    const executor = createPivotComputationWorkerExecutor();
    executor.prewarm();
    const worker = FakeWorker.instances[0]!;
    const execution = executor.execute(input);

    if (event === "onerror") worker.onerror?.({ message: "module load blocked" } as ErrorEvent);
    else worker.onmessageerror?.({data: undefined} as MessageEvent);
    const output = await execution.result;
    const subsequentOutput = await executor.execute(input).result;

    expect(output.result.rowTree[0]?.value).toBe("East");
    expect(subsequentOutput.result.rowTree[0]?.value).toBe("East");
    expect(FakeWorker.instances).toHaveLength(1);
    expect(worker.terminated).toBe(true);
    expect(worker.onerror).toBeNull();
    expect(worker.onmessageerror).toBeNull();
  });

  it("returns control before a worker result and restores the response", async () => {
    vi.stubGlobal("Worker", FakeWorker);
    const executor = createPivotComputationWorkerExecutor();
    const execution = executor.execute(input);
    const worker = FakeWorker.instances[0]!;
    let settled = false;
    void execution.result.finally(() => {
      settled = true;
    });

    await Promise.resolve();
    expect(settled).toBe(false);
    expect(worker.postedMessage).not.toBeNull();
    expect(worker.terminated).toBe(false);

    worker.complete();
    const result = await execution.result;

    expect(result.result.rowTree[0]?.value).toBe("East");
    expect(worker.terminated).toBe(false);
  });

  it("reuses the worker-resident dataset for the same immutable source", async () => {
    vi.stubGlobal("Worker", FakeWorker);
    const executor = createPivotComputationWorkerExecutor(1);

    const first = executor.execute(input);
    const worker = FakeWorker.instances[0]!;
    expect(worker.postedMessage?.request.datasetIncluded).toBe(true);
    worker.complete();
    await first.result;

    const second = executor.execute({
      ...input,
      definition: {
        ...input.definition,
        rowFieldIds: [],
      },
    });
    expect(FakeWorker.instances).toHaveLength(1);
    expect(worker.postedMessage?.request.datasetIncluded).toBe(false);
    expect(worker.postedMessage?.request.datasetOutputCached).toBe(true);
    expect(worker.postedMessage?.request.payload).not.toHaveProperty("fields");
    expect(worker.postedMessage?.request.payload).not.toHaveProperty("records");

    worker.complete();
    const result = await second.result;
    expect(result.result.rowTree).toHaveLength(0);
    expect(worker.terminated).toBe(false);
  });

  it("does not replace cached source output with materialized grouping fields", async () => {
    vi.stubGlobal("Worker", FakeWorker);
    const executor = createPivotComputationWorkerExecutor(1);
    const worker = (): FakeWorker => FakeWorker.instances[0]!;

    const ungrouped = executor.execute(input);
    worker().complete();
    const ungroupedOutput = await ungrouped.result;

    const grouped = executor.execute({
      ...input,
      definition: {
        ...input.definition,
        manualGroupings: [{
          fieldId: "region",
          fieldName: "Region groups",
          groups: [{
            id: "region:manual-group:1",
            name: "East group",
            items: ["East", "West"],
          }],
        }],
      },
    });
    expect(worker().postedMessage?.request.datasetOutputCached).toBeUndefined();
    worker().complete();
    const groupedOutput = await grouped.result;
    expect(groupedOutput.fields).toHaveLength(3);

    const ungroupedAgain = executor.execute(input);
    expect(worker().postedMessage?.request.datasetOutputCached).toBe(true);
    worker().complete();
    const ungroupedAgainOutput = await ungroupedAgain.result;
    expect(ungroupedAgainOutput.fields).toEqual(ungroupedOutput.fields);
    expect(ungroupedAgainOutput.fields).toHaveLength(2);
  });

  it("sends a changed source and evicts the least recently used dataset", async () => {
    vi.stubGlobal("Worker", FakeWorker);
    const executor = createPivotComputationWorkerExecutor(1);
    const inputs = [1, 2, 3].map((sales) => ({
      ...input,
      records: [{
        region: "East",
        sales: numberBackend.fromNumber(sales),
      }],
    }));

    for (const sourceInput of inputs) {
      const execution = executor.execute(sourceInput);
      FakeWorker.instances[0]!.complete();
      await execution.result;
    }

    const worker = FakeWorker.instances[0]!;
    expect(worker.postedMessage?.request.datasetIncluded).toBe(true);
    expect(worker.postedMessage?.evictDatasetIds).toHaveLength(1);
    expect(worker.datasetCache.size).toBe(2);

    const firstAgain = executor.execute(inputs[0]!);
    expect(worker.postedMessage?.request.datasetIncluded).toBe(true);
    worker.complete();
    await firstAgain.result;
  });

  it("terminates the worker and rejects a canceled execution", async () => {
    vi.stubGlobal("Worker", FakeWorker);
    const executor = createPivotComputationWorkerExecutor();
    const execution = executor.execute(input);
    const worker = FakeWorker.instances[0]!;

    execution.cancel();

    await expect(execution.result).rejects.toBeInstanceOf(
      PivotComputationCanceledError,
    );
    expect(worker.terminated).toBe(true);
  });

  it("bounds the number of concurrently active workers", async () => {
    vi.stubGlobal("Worker", FakeWorker);
    const executor = createPivotComputationWorkerExecutor(2);
    const executions = [
      executor.execute(input),
      executor.execute(input),
      executor.execute(input),
    ];

    expect(FakeWorker.instances).toHaveLength(2);

    FakeWorker.instances[0]!.complete();
    await executions[0]!.result;

    expect(FakeWorker.instances).toHaveLength(2);
    expect(FakeWorker.instances[0]!.postedMessage).not.toBeNull();

    FakeWorker.instances[1]!.complete();
    FakeWorker.instances[0]!.complete();
    await Promise.all(executions.map((execution) => execution.result));
  });

  it("cancels queued work without creating another worker", async () => {
    vi.stubGlobal("Worker", FakeWorker);
    const executor = createPivotComputationWorkerExecutor(1);
    const activeExecution = executor.execute(input);
    const queuedExecution = executor.execute(input);

    queuedExecution.cancel();

    await expect(queuedExecution.result).rejects.toBeInstanceOf(
      PivotComputationCanceledError,
    );
    expect(FakeWorker.instances).toHaveLength(1);

    FakeWorker.instances[0]!.complete();
    await activeExecution.result;
    expect(FakeWorker.instances).toHaveLength(1);
  });

  it("does not start queued workers while canceling a batch", async () => {
    vi.stubGlobal("Worker", FakeWorker);
    const executor = createPivotComputationWorkerExecutor(2);
    const executions = [
      executor.execute(input),
      executor.execute(input),
      executor.execute(input),
      executor.execute(input),
    ];

    for (const execution of executions) execution.cancel();

    const results = await Promise.allSettled(
      executions.map((execution) => execution.result),
    );
    expect(results).toHaveLength(4);
    expect(results.every((result) => result.status === "rejected")).toBe(true);
    expect(FakeWorker.instances).toHaveLength(2);
  });
});
