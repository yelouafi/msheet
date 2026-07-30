import {
  executePivotComputationTransportRequest,
  type PivotComputationTransportRequest,
  type PivotComputationTransportResponse,
} from "@msheet/workbook";

interface PivotComputationWorkerRequest {
  id: number;
  request: PivotComputationTransportRequest;
}

interface PivotComputationWorkerResponse {
  id: number;
  response: PivotComputationTransportResponse;
}

const workerScope = self as unknown as {
  onmessage:
    | ((event: MessageEvent<PivotComputationWorkerRequest>) => void)
    | null;
  postMessage(message: PivotComputationWorkerResponse): void;
};

workerScope.onmessage = (event) => {
  workerScope.postMessage({
    id: event.data.id,
    response: executePivotComputationTransportRequest(event.data.request),
  });
};

export {};
