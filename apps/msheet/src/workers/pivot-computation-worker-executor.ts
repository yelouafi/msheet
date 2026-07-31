import {
  createPivotComputationTransportRequest,
  PivotComputationCanceledError,
  restorePivotComputationTransportOutput,
  type ComputePivotResultInput,
  type PivotComputationExecution,
  type PivotComputationExecutor,
  type PivotComputationOutput,
  type PivotComputationTransportResponse,
} from "@msheet/workbook";

interface PivotComputationWorkerResponse {
  id: number;
  response: PivotComputationTransportResponse;
}

interface QueuedPivotComputation {
  input: ComputePivotResultInput;
  reject: (error: unknown) => void;
  resolve: (output: PivotComputationOutput) => void;
  settled: boolean;
  started: boolean;
  worker: Worker | null;
}

let nextWorkerRequestId = 1;

const DEFAULT_MAX_CONCURRENT_PIVOT_WORKERS = 4;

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
  private activeWorkerCount = 0;
  private readonly queue: QueuedPivotComputation[] = [];
  private queueStartScheduled = false;

  constructor(private readonly maxConcurrency: number) {}

  execute(input: ComputePivotResultInput): PivotComputationExecution {
    let computation!: QueuedPivotComputation;
    const result = new Promise<PivotComputationOutput>((resolve, reject) => {
      computation = {
        input,
        reject,
        resolve,
        settled: false,
        started: false,
        worker: null,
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
        );
      },
      result,
    };
  }

  private startQueuedComputations(): void {
    while (
      this.activeWorkerCount < this.maxConcurrency
      && this.queue.length > 0
    ) {
      const computation = this.queue.shift()!;
      if (computation.settled) continue;
      this.startComputation(computation);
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

  private startComputation(computation: QueuedPivotComputation): void {
    computation.started = true;
    this.activeWorkerCount += 1;

    try {
      const id = nextWorkerRequestId;
      nextWorkerRequestId += 1;
      const worker = createWorker();
      computation.worker = worker;
      worker.onmessage = (
        event: MessageEvent<PivotComputationWorkerResponse>,
      ) => {
        if (event.data.id !== id || computation.settled) return;
        try {
          const output = restorePivotComputationTransportOutput(
            event.data.response,
          );
          this.finishComputation(
            computation,
            () => computation.resolve(output),
          );
        } catch (error) {
          this.finishComputation(
            computation,
            () => computation.reject(error),
          );
        }
      };
      worker.onerror = (event) => {
        if (computation.settled) return;
        this.finishComputation(
          computation,
          () => computation.reject(new Error(
            event.message || "PivotTable computation worker failed.",
          )),
        );
      };
      worker.postMessage({
        id,
        request: createPivotComputationTransportRequest(computation.input),
      });
    } catch (error) {
      this.finishComputation(
        computation,
        () => computation.reject(error),
      );
    }
  }

  private finishComputation(
    computation: QueuedPivotComputation,
    settleResult: () => void,
  ): void {
    if (computation.settled) return;
    computation.settled = true;
    this.cleanupWorker(computation);
    if (computation.started) {
      computation.started = false;
      this.activeWorkerCount -= 1;
    }
    this.scheduleQueuedComputations();
    settleResult();
  }

  private cleanupWorker(computation: QueuedPivotComputation): void {
    const worker = computation.worker;
    if (!worker) return;
    computation.worker = null;
    worker.onmessage = null;
    worker.onerror = null;
    worker.terminate();
  }
}

export function createPivotComputationWorkerExecutor(
  maxConcurrency = DEFAULT_MAX_CONCURRENT_PIVOT_WORKERS,
): PivotComputationExecutor {
  if (!Number.isInteger(maxConcurrency) || maxConcurrency < 1) {
    throw new RangeError("Pivot worker concurrency must be a positive integer.");
  }
  return new QueuedPivotComputationWorkerExecutor(maxConcurrency);
}

export const pivotComputationWorkerExecutor =
  createPivotComputationWorkerExecutor();
