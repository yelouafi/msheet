import { numberBackend } from "@msheet/core/numeric";
import {
  executePivotComputationTransportRequest,
  PivotComputationCanceledError,
  type ComputePivotResultInput,
  type PivotComputationTransportRequest,
  type PivotComputationTransportResponse,
} from "@msheet/workbook";
import { afterEach, describe, expect, it, vi } from "vitest";
import {
  createPivotComputationWorkerExecutor,
  pivotComputationWorkerExecutor,
} from "../pivot-computation-worker-executor";

interface PostedWorkerMessage {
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
  onmessage: ((event: MessageEvent<ReturnedWorkerMessage>) => void) | null =
    null;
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
    this.onmessage?.({
      data: {
        id: this.postedMessage.id,
        response: executePivotComputationTransportRequest(
          this.postedMessage.request,
        ),
      },
    } as MessageEvent<ReturnedWorkerMessage>);
  }
}

const input: ComputePivotResultInput = {
  fields: [
    { id: "region", name: "Region" },
    { id: "sales", name: "Sales" },
  ],
  records: [{
    region: "East",
    sales: numberBackend.fromNumber(20),
  }],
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

  it("returns control before a worker result and restores the response", async () => {
    vi.stubGlobal("Worker", FakeWorker);
    const execution = pivotComputationWorkerExecutor.execute(input);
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
    expect(worker.terminated).toBe(true);
  });

  it("terminates the worker and rejects a canceled execution", async () => {
    vi.stubGlobal("Worker", FakeWorker);
    const execution = pivotComputationWorkerExecutor.execute(input);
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

    expect(FakeWorker.instances).toHaveLength(3);
    expect(FakeWorker.instances[2]!.postedMessage).not.toBeNull();

    FakeWorker.instances[1]!.complete();
    FakeWorker.instances[2]!.complete();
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
