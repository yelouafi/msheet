import { numberBackend } from "@msheet/core/numeric";
import {
  executePivotComputationTransportRequest,
  PivotComputationCanceledError,
  type ComputePivotResultInput,
  type PivotComputationTransportRequest,
  type PivotComputationTransportResponse,
} from "@msheet/workbook";
import { afterEach, describe, expect, it, vi } from "vitest";
import { pivotComputationWorkerExecutor } from "../pivot-computation-worker-executor";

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
});
