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

let nextWorkerRequestId = 1;

function createWorker(): Worker {
  return new Worker(
    new URL("./pivot-computation.worker.ts", import.meta.url),
    {
      name: "msheet-pivot-computation",
      type: "module",
    },
  );
}

export const pivotComputationWorkerExecutor: PivotComputationExecutor = {
  execute(input: ComputePivotResultInput): PivotComputationExecution {
    const id = nextWorkerRequestId;
    nextWorkerRequestId += 1;
    const worker = createWorker();
    let settled = false;
    let rejectResult!: (error: unknown) => void;

    const cleanup = (): void => {
      worker.onmessage = null;
      worker.onerror = null;
      worker.terminate();
    };

    const result = new Promise<PivotComputationOutput>((resolve, reject) => {
      rejectResult = reject;
      worker.onmessage = (
        event: MessageEvent<PivotComputationWorkerResponse>,
      ) => {
        if (event.data.id !== id || settled) return;
        settled = true;
        cleanup();
        try {
          resolve(restorePivotComputationTransportOutput(event.data.response));
        } catch (error) {
          reject(error);
        }
      };
      worker.onerror = (event) => {
        if (settled) return;
        settled = true;
        cleanup();
        reject(new Error(
          event.message || "PivotTable computation worker failed.",
        ));
      };
      try {
        worker.postMessage({
          id,
          request: createPivotComputationTransportRequest(input),
        });
      } catch (error) {
        settled = true;
        cleanup();
        reject(error);
      }
    });

    return {
      cancel(): void {
        if (settled) return;
        settled = true;
        cleanup();
        rejectResult(new PivotComputationCanceledError());
      },
      result,
    };
  },
};
