import {
  createPivotComputationTransportRequest,
  PivotComputationCanceledError,
  restorePivotComputationTransportOutput,
  synchronousPivotComputationExecutor,
  validatePivotAllocationLimit,
  type ComputePivotResultInput,
  type PivotComputationExecution,
  type PivotComputationExecutionOptions,
  type PivotComputationExecutor,
  type PivotComputationOutput,
  type PivotComputationTransportDatasetOutput,
  type PivotComputationTransportResponse,
} from "@msheet/pivot";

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
  allocatedCells: number;
  allocationLimit?: number;
  datasetId: string;
  fallbackExecution: PivotComputationExecution | null;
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
  dispose(): void;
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
  readonly acceptsImmutableDataset = true as const;
  private readonly datasetIdsByRecords = new WeakMap<
    object,
    WeakMap<object, string>
  >();
  private readonly queue: QueuedPivotComputation[] = [];
  private readonly computations = new Set<QueuedPivotComputation>();
  private disposed = false;
  private queueStartScheduled = false;
  private prewarmRequested = false;
  private workerUnavailable = false;
  private readonly workerSlots: PivotComputationWorkerSlot[] = [];

  constructor(private readonly maxConcurrency: number) {}

  prewarm(): void {
    if (this.disposed || this.prewarmRequested || this.workerUnavailable) return;
    let workerSlot: PivotComputationWorkerSlot | null;
    try { workerSlot = this.acquireWorkerSlot(); }
    catch {
      this.markWorkerUnavailable(null);
      return;
    }
    if (!workerSlot) return;
    this.prewarmRequested = true;
    try {
      workerSlot.worker.postMessage({
        id: PIVOT_WORKER_PREWARM_REQUEST_ID,
        request: PIVOT_WORKER_PREWARM_REQUEST,
      } satisfies PivotComputationWorkerRequest);
    } catch {
      this.markWorkerUnavailable(workerSlot);
      this.disposeWorkerSlot(workerSlot);
    }
  }

  execute(input: ComputePivotResultInput, options: PivotComputationExecutionOptions = {}): PivotComputationExecution {
    if (this.disposed) throw new Error("Pivot worker executor is disposed.");
    const allocationLimit = options.allocationLimit;
    validatePivotAllocationLimit(allocationLimit);
    let computation!: QueuedPivotComputation;
    const result = new Promise<PivotComputationOutput>((resolve, reject) => {
      computation = {
        allocatedCells: 0,
        ...(allocationLimit === undefined ? {} : {allocationLimit}),
        datasetId: this.getDatasetId(input),
        fallbackExecution: null,
        input,
        reject,
        resolve,
        settled: false,
        started: false,
        workerSlot: null,
      };
    });
    this.computations.add(computation);
    this.queue.push(computation);
    this.startQueuedComputations();

    return {
      cancel: (): void => this.cancelComputation(computation),
      result,
      get allocatedCells() {return computation.allocatedCells;},
    };
  }

  dispose(): void {
    if (this.disposed) return;
    this.disposed = true;
    this.queue.length = 0;
    for (const computation of [...this.computations]) this.cancelComputation(computation);
    for (const slot of [...this.workerSlots]) this.disposeWorkerSlot(slot);
  }

  private cancelComputation(computation: QueuedPivotComputation): void {
    if (computation.settled) return;
    computation.fallbackExecution?.cancel();
    if (!computation.started) {
      const queueIndex = this.queue.indexOf(computation);
      if (queueIndex >= 0) this.queue.splice(queueIndex, 1);
    }
    this.finishComputation(computation, () => computation.reject(new PivotComputationCanceledError()), false);
  }

  private startQueuedComputations(): void {
    if (this.disposed) return;
    while (this.queue.length > 0) {
      if (this.workerUnavailable) {
        const computation = this.queue.shift()!;
        if (computation.settled) continue;
        computation.started = true;
        this.startSynchronousFallback(computation, null);
        continue;
      }
      let workerSlot: PivotComputationWorkerSlot | null;
      try {
        workerSlot = this.acquireWorkerSlot();
      } catch {
        this.markWorkerUnavailable(null);
        continue;
      }
      if (!workerSlot) return;
      const computation = this.queue.shift()!;
      if (computation.settled) continue;
      this.startComputation(computation, workerSlot);
    }
  }

  private scheduleQueuedComputations(): void {
    if (this.disposed || this.queueStartScheduled) return;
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
          allocationLimit: computation.allocationLimit,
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
    } catch {
      this.markWorkerUnavailable(workerSlot);
      this.startSynchronousFallback(computation, workerSlot);
    }
  }

  private startSynchronousFallback(
    computation: QueuedPivotComputation,
    workerSlot: PivotComputationWorkerSlot | null,
  ): void {
    if (computation.settled) return;
    if (workerSlot) {
      computation.workerSlot = null;
      workerSlot.busy = false;
      workerSlot.computation = null;
      workerSlot.requestId = null;
      this.disposeWorkerSlot(workerSlot);
    }
    const fallbackExecution = synchronousPivotComputationExecutor.execute(
      computation.input,
      {allocationLimit: computation.allocationLimit},
    );
    computation.fallbackExecution = fallbackExecution;
    this.scheduleQueuedComputations();
    void fallbackExecution.result.then(
      (output) => {
        computation.allocatedCells = fallbackExecution.allocatedCells ?? 0;
        this.finishComputation(
          computation,
          () => computation.resolve(output),
          false,
        );
      },
      (error: unknown) => {
        computation.allocatedCells = fallbackExecution.allocatedCells ?? 0;
        this.finishComputation(
          computation,
          () => computation.reject(error),
          false,
        );
      },
    );
  }

  private finishComputation(
    computation: QueuedPivotComputation,
    settleResult: () => void,
    keepWorker: boolean,
  ): void {
    if (computation.settled) return;
    computation.settled = true;
    this.computations.delete(computation);
    const workerSlot = computation.workerSlot;
    computation.workerSlot = null;
    computation.fallbackExecution = null;
    computation.started = false;
    if (workerSlot) {
      workerSlot.busy = false;
      workerSlot.computation = null;
      workerSlot.requestId = null;
      if (!keepWorker || this.workerUnavailable) {
        this.disposeWorkerSlot(workerSlot);
      }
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
        const used = event.data.response.allocatedCells;
        if (!Number.isSafeInteger(used) || used < 0 || used > (computation.allocationLimit ?? Number.MAX_SAFE_INTEGER)) {
          this.markWorkerUnavailable(workerSlot);
          this.finishComputation(computation, () => computation.reject(new Error("Invalid Pivot worker allocation accounting.")), false);
          return;
        }
        computation.allocatedCells = used;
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
    const handleWorkerFailure = () => {
      const computation = workerSlot.computation;
      this.markWorkerUnavailable(workerSlot);
      if (!computation || computation.settled) {
        this.disposeWorkerSlot(workerSlot);
        this.scheduleQueuedComputations();
        return;
      }
      this.startSynchronousFallback(computation, workerSlot);
    };
    worker.onerror = handleWorkerFailure;
    worker.onmessageerror = handleWorkerFailure;
    this.workerSlots.push(workerSlot);
    return workerSlot;
  }

  private markWorkerUnavailable(
    failedWorkerSlot: PivotComputationWorkerSlot | null,
  ): void {
    this.prewarmRequested = false;
    this.workerUnavailable = true;
    for (const workerSlot of [...this.workerSlots]) {
      if (workerSlot !== failedWorkerSlot && !workerSlot.busy) {
        this.disposeWorkerSlot(workerSlot);
      }
    }
  }

  private disposeWorkerSlot(workerSlot: PivotComputationWorkerSlot): void {
    const index = this.workerSlots.indexOf(workerSlot);
    if (index >= 0) this.workerSlots.splice(index, 1);
    workerSlot.worker.onmessage = null;
    workerSlot.worker.onerror = null;
    workerSlot.worker.onmessageerror = null;
    workerSlot.worker.terminate();
    workerSlot.datasets.clear();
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
