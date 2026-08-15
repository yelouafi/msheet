import {
  executePivotComputationTransportRequest,
  type PivotComputationTransportDatasetCache,
  type PivotComputationTransportRequest,
  type PivotComputationTransportResponse,
} from "@msheet/workbook";

interface PivotComputationWorkerRequest {
  evictDatasetIds?: readonly string[];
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

const datasetCache: PivotComputationTransportDatasetCache = new Map();

workerScope.onmessage = (event) => {
  for (const datasetId of event.data.evictDatasetIds ?? []) {
    datasetCache.delete(datasetId);
  }
  workerScope.postMessage({
    id: event.data.id,
    response: executePivotComputationTransportRequest(
      event.data.request,
      datasetCache,
    ),
  });
};

export {};
