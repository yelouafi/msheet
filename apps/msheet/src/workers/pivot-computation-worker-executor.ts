import {
  createPivotComputationTransportRequest,
  PivotComputationCanceledError,
  restorePivotComputationTransportOutput,
  type ComputePivotResultInput,
  type PivotComputationExecution,
  type PivotComputationExecutor,
  type PivotComputationOutput,
  type PivotComputationTransportDatasetOutput,
  type PivotComputationTransportResponse,
} from "@msheet/workbook";

interface PivotComputationWorkerResponse {
  id: number;
  response: PivotComputationTransportResponse;
}

interface PivotComputationWorkerRequest {
  evictDatasetIds?: readonly string[];
  id: number;
  request: ReturnType<typeof createPivotComputationTransportRequest>;
}

interface QueuedPivotComputation {
  datasetId: string;
  input: ComputePivotResultInput;
  reject: (error: unknown) => void;
  resolve: (output: PivotComputationOutput) => void;
  settled: boolean;
  started: boolean;
  workerSlot: PivotComputationWorkerSlot | null;
}

interface PivotComputationWorkerSlot {
  busy: boolean;
  computation: QueuedPivotComputation | null;
  datasets: Map<string, PivotComputationWorkerDatasetState>;
  requestId: number | null;
  worker: Worker;
}

interface PivotComputationWorkerDatasetState {
  output?: PivotComputationTransportDatasetOutput;
}

export interface PivotComputationWorkerExecutor
extends PivotComputationExecutor {
  prewarm(): void;
}

let nextWorkerRequestId = 1;
let nextWorkerDatasetId = 1;

const DEFAULT_MAX_CONCURRENT_PIVOT_WORKERS = 4;
const MAX_CACHED_PIVOT_DATASETS_PER_WORKER = 2;
const PIVOT_WORKER_PREWARM_REQUEST_ID = 0;
const PIVOT_WORKER_PREWARM_REQUEST = createPivotComputationTransportRequest({
  fields: [{ id: "warmup", name: "Warmup" }],
  records: [{ warmup: "ready" }],
  definition: {
    rowFieldIds: ["warmup"],
    columnFieldIds: [],
    filters: [],
    measures: [],
  },
});

function createWorker(): Worker {
  return new Worker(
    new URL("./pivot-computation.worker.ts", import.meta.url),
    {
      name: "msheet-pivot-computation",
      type: "module",
    },
  );
}

class QueuedPivotComputationWorkerExecutor
implements PivotComputationExecutor {
  private readonly datasetIdsByRecords = new WeakMap<
    object,
    WeakMap<object, string>
  >();
  private readonly queue: QueuedPivotComputation[] = [];
  private queueStartScheduled = false;
  private prewarmRequested = false;
  private readonly workerSlots: PivotComputationWorkerSlot[] = [];

  constructor(private readonly maxConcurrency: number) {}

  prewarm(): void {
    if (this.prewarmRequested) return;
    const workerSlot = this.acquireWorkerSlot();
    if (!workerSlot) return;
    this.prewarmRequested = true;
    try {
      workerSlot.worker.postMessage({
        id: PIVOT_WORKER_PREWARM_REQUEST_ID,
        request: PIVOT_WORKER_PREWARM_REQUEST,
      } satisfies PivotComputationWorkerRequest);
    } catch {
      this.prewarmRequested = false;
      this.disposeWorkerSlot(workerSlot);
    }
  }

  execute(input: ComputePivotResultInput): PivotComputationExecution {
    let computation!: QueuedPivotComputation;
    const result = new Promise<PivotComputationOutput>((resolve, reject) => {
      computation = {
        datasetId: this.getDatasetId(input),
        input,
        reject,
        resolve,
        settled: false,
        started: false,
        workerSlot: null,
      };
    });
    this.queue.push(computation);
    this.startQueuedComputations();

    return {
      cancel: (): void => {
        if (computation.settled) return;
        if (!computation.started) {
          const queueIndex = this.queue.indexOf(computation);
          if (queueIndex >= 0) this.queue.splice(queueIndex, 1);
        }
        this.finishComputation(
          computation,
          () => computation.reject(new PivotComputationCanceledError()),
          false,
        );
      },
      result,
    };
  }

  private startQueuedComputations(): void {
    while (this.queue.length > 0) {
      const workerSlot = this.acquireWorkerSlot();
      if (!workerSlot) return;
      const computation = this.queue.shift()!;
      if (computation.settled) continue;
      this.startComputation(computation, workerSlot);
    }
  }

  private scheduleQueuedComputations(): void {
    if (this.queueStartScheduled) return;
    this.queueStartScheduled = true;
    queueMicrotask(() => {
      this.queueStartScheduled = false;
      this.startQueuedComputations();
    });
  }

  private startComputation(
    computation: QueuedPivotComputation,
    workerSlot: PivotComputationWorkerSlot,
  ): void {
    computation.started = true;
    computation.workerSlot = workerSlot;
    workerSlot.busy = true;
    workerSlot.computation = computation;

    try {
      const id = nextWorkerRequestId;
      nextWorkerRequestId += 1;
      workerSlot.requestId = id;
      const datasetState = workerSlot.datasets.get(computation.datasetId);
      const datasetIncluded = !datasetState;
      const evictDatasetIds = datasetIncluded
        ? this.getDatasetIdsToEvict(workerSlot)
        : [];
      const request = createPivotComputationTransportRequest(
        computation.input,
        {
          datasetId: computation.datasetId,
          includeDataset: datasetIncluded,
          reuseDatasetOutput: Boolean(
            datasetState?.output
            && !hasPivotMaterializedGroupings(computation.input),
          ),
        },
      );
      for (const datasetId of evictDatasetIds) {
        workerSlot.datasets.delete(datasetId);
      }
      workerSlot.datasets.delete(computation.datasetId);
      workerSlot.datasets.set(computation.datasetId, datasetState ?? {});
      workerSlot.worker.postMessage({
        ...(evictDatasetIds.length > 0 ? { evictDatasetIds } : {}),
        id,
        request,
      } satisfies PivotComputationWorkerRequest);
    } catch (error) {
      this.finishComputation(
        computation,
        () => computation.reject(error),
        false,
      );
    }
  }

  private finishComputation(
    computation: QueuedPivotComputation,
    settleResult: () => void,
    keepWorker: boolean,
  ): void {
    if (computation.settled) return;
    computation.settled = true;
    const workerSlot = computation.workerSlot;
    computation.workerSlot = null;
    computation.started = false;
    if (workerSlot) {
      workerSlot.busy = false;
      workerSlot.computation = null;
      workerSlot.requestId = null;
      if (!keepWorker) this.disposeWorkerSlot(workerSlot);
    }
    this.scheduleQueuedComputations();
    settleResult();
  }

  private acquireWorkerSlot(): PivotComputationWorkerSlot | null {
    const idle = this.workerSlots.find((candidate) => !candidate.busy);
    if (idle) return idle;
    if (this.workerSlots.length >= this.maxConcurrency) return null;

    const worker = createWorker();
    const workerSlot: PivotComputationWorkerSlot = {
      busy: false,
      computation: null,
      datasets: new Map(),
      requestId: null,
      worker,
    };
    worker.onmessage = (event: MessageEvent<PivotComputationWorkerResponse>) => {
      const computation = workerSlot.computation;
      if (
        !computation
        || computation.settled
        || event.data.id !== workerSlot.requestId
      ) {
        return;
      }
      try {
        const datasetState = workerSlot.datasets.get(computation.datasetId);
        const output = restorePivotComputationTransportOutput(
          event.data.response,
          datasetState?.output,
        );
        if (!hasPivotMaterializedGroupings(computation.input)) {
          workerSlot.datasets.set(computation.datasetId, {
            output: {
              fields: output.fields,
              sourceMembers: output.sourceMembers,
            },
          });
        }
        this.finishComputation(
          computation,
          () => computation.resolve(output),
          true,
        );
      } catch (error) {
        this.finishComputation(
          computation,
          () => computation.reject(error),
          true,
        );
      }
    };
    worker.onerror = (event) => {
      const computation = workerSlot.computation;
      if (!computation || computation.settled) {
        this.disposeWorkerSlot(workerSlot);
        return;
      }
      this.finishComputation(
        computation,
        () => computation.reject(new Error(
          event.message || "PivotTable computation worker failed.",
        )),
        false,
      );
    };
    this.workerSlots.push(workerSlot);
    return workerSlot;
  }

  private disposeWorkerSlot(workerSlot: PivotComputationWorkerSlot): void {
    const index = this.workerSlots.indexOf(workerSlot);
    if (index >= 0) this.workerSlots.splice(index, 1);
    workerSlot.worker.onmessage = null;
    workerSlot.worker.onerror = null;
    workerSlot.worker.terminate();
  }

  private getDatasetId(input: ComputePivotResultInput): string {
    const records = input.records as object;
    const fields = input.fields as object;
    let idsByFields = this.datasetIdsByRecords.get(records);
    if (!idsByFields) {
      idsByFields = new WeakMap();
      this.datasetIdsByRecords.set(records, idsByFields);
    }
    const existing = idsByFields.get(fields);
    if (existing) return existing;
    const datasetId = `pivot-dataset-${nextWorkerDatasetId}`;
    nextWorkerDatasetId += 1;
    idsByFields.set(fields, datasetId);
    return datasetId;
  }

  private getDatasetIdsToEvict(
    workerSlot: PivotComputationWorkerSlot,
  ): string[] {
    const evicted: string[] = [];
    const datasetIds = [...workerSlot.datasets.keys()];
    while (
      datasetIds.length - evicted.length
      >= MAX_CACHED_PIVOT_DATASETS_PER_WORKER
    ) {
      const datasetId = datasetIds[evicted.length];
      if (!datasetId) break;
      evicted.push(datasetId);
    }
    return evicted;
  }
}

function hasPivotMaterializedGroupings(input: ComputePivotResultInput): boolean {
  return (input.definition.dateGroupings?.length ?? 0) > 0
    || (input.definition.numericGroupings?.length ?? 0) > 0
    || (input.definition.manualGroupings?.length ?? 0) > 0;
}

export function createPivotComputationWorkerExecutor(
  maxConcurrency = DEFAULT_MAX_CONCURRENT_PIVOT_WORKERS,
): PivotComputationWorkerExecutor {
  if (!Number.isInteger(maxConcurrency) || maxConcurrency < 1) {
    throw new RangeError("Pivot worker concurrency must be a positive integer.");
  }
  return new QueuedPivotComputationWorkerExecutor(maxConcurrency);
}

export const pivotComputationWorkerExecutor =
  createPivotComputationWorkerExecutor();
