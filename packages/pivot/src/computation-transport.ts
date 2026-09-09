import {
  ErrorType,
  SpreadsheetError,
  isError,
} from "@msheet/core/errors";
import { numberBackend } from "@msheet/core/numeric";
import {
  createPivotComputationJob,
  PivotComputationCanceledError,
  runPivotComputationJobWithOutput,
  type PivotComputationJobMetrics,
  type PivotComputationOutput,
} from "./computation-job";
import {
  PivotComputationError,
  type ComputePivotResultInput,
  type PivotComputationErrorCode,
  type PivotResult,
} from "./types";
import type { PivotSourceMember } from "./source-member";
import {createPivotAllocationTracker, PivotAllocationLimitError, reservePivotCells, validatePivotAllocationLimit, type PivotAllocationBudget} from "./allocation";

const PIVOT_COMPUTATION_TRANSPORT_SCHEMA_VERSION = 5 as const;
const SPREADSHEET_ERROR_MARKER = "__msheetPivotSpreadsheetError";

interface EncodedSpreadsheetError {
  [SPREADSHEET_ERROR_MARKER]: true;
  message?: string;
  type: ErrorType;
}

export interface PivotComputationTransportRequest {
  schemaVersion: typeof PIVOT_COMPUTATION_TRANSPORT_SCHEMA_VERSION;
  numericBackendId: "number";
  spreadsheetErrorsEncoded: boolean;
  datasetId?: string;
  datasetIncluded?: boolean;
  datasetOutputCached?: boolean;
  allocationLimit?: number;
  payload: unknown;
}

export interface PivotComputationTransportDatasetState {
  fields: ComputePivotResultInput["fields"];
  records: ComputePivotResultInput["records"];
  sourceMembers?: readonly PivotSourceMember[];
}

export type PivotComputationTransportDatasetCache = Map<
  string,
  PivotComputationTransportDatasetState
>;

export interface PivotComputationTransportDatasetOutput {
  fields: PivotComputationOutput["fields"];
  sourceMembers: PivotComputationOutput["sourceMembers"];
}

export interface CreatePivotComputationTransportRequestOptions {
  datasetId?: string;
  includeDataset?: boolean;
  reuseDatasetOutput?: boolean;
  allocationLimit?: number;
}

export interface PivotComputationTransportFailure {
  code?: PivotComputationErrorCode;
  message: string;
  name: string;
}

export type PivotComputationTransportResponse =
  | {
      ok: true;
      allocatedCells: number;
      datasetOutputOmitted?: boolean;
      metrics: PivotComputationJobMetrics;
      spreadsheetErrorsEncoded: boolean;
      outputPayload: unknown;
    }
  | {
      ok: false;
      allocatedCells: number;
      error: PivotComputationTransportFailure;
    };

function encodeTransportValue(value: unknown, allocation?: PivotAllocationBudget): unknown {
  if (isError(value)) {
    reservePivotCells(allocation, 1);
    return {
      [SPREADSHEET_ERROR_MARKER]: true,
      type: value.type,
      ...(value.message !== undefined ? { message: value.message } : {}),
    } satisfies EncodedSpreadsheetError;
  }
  if (Array.isArray(value)) {
    reservePivotCells(allocation, value.length + 1);
    return value.map(item => encodeTransportValue(item, allocation));
  }
  if (value && typeof value === "object") {
    reservePivotCells(allocation, Object.keys(value).length + 1);
    return Object.fromEntries(
      Object.entries(value).map(([key, entry]) => [
        key,
        encodeTransportValue(entry, allocation),
      ]),
    );
  }
  return value;
}

function isEncodedSpreadsheetError(
  value: object,
): value is EncodedSpreadsheetError {
  return SPREADSHEET_ERROR_MARKER in value
    && value[SPREADSHEET_ERROR_MARKER as keyof typeof value] === true
    && "type" in value
    && Object.values(ErrorType).includes(
      value.type as ErrorType,
    );
}

function decodeTransportValue(value: unknown, allocation?: PivotAllocationBudget): unknown {
  if (Array.isArray(value)) {
    reservePivotCells(allocation, value.length + 1);
    return value.map(item => decodeTransportValue(item, allocation));
  }
  if (value && typeof value === "object") {
    reservePivotCells(allocation, Object.keys(value).length + 1);
    if (isEncodedSpreadsheetError(value)) {
      return new SpreadsheetError(value.type, value.message);
    }
    return Object.fromEntries(
      Object.entries(value).map(([key, entry]) => [
        key,
        decodeTransportValue(entry, allocation),
      ]),
    );
  }
  return value;
}

function containsSpreadsheetError(value: unknown): boolean {
  const pending = [value];
  while (pending.length > 0) {
    const current = pending.pop();
    if (isError(current)) return true;
    if (Array.isArray(current)) {
      for (const item of current) pending.push(item);
      continue;
    }
    if (current && typeof current === "object") {
      for (const item of Object.values(current)) pending.push(item);
    }
  }
  return false;
}

export function createPivotComputationTransportRequest(
  input: ComputePivotResultInput,
  options: CreatePivotComputationTransportRequestOptions = {},
): PivotComputationTransportRequest {
  validatePivotAllocationLimit(options.allocationLimit);
  if (input.numericBackend && input.numericBackend.id !== numberBackend.id) {
    throw new Error(
      `Pivot computation transport does not support numeric backend "${input.numericBackend.id}".`,
    );
  }
  if (options.includeDataset === false && !options.datasetId) {
    throw new Error(
      "A PivotTable transport dataset id is required to reuse a dataset.",
    );
  }
  if (options.reuseDatasetOutput && options.includeDataset !== false) {
    throw new Error(
      "A PivotTable dataset output can only be reused with a cached dataset.",
    );
  }
  const { numericBackend: _numericBackend, ...fullPayload } = input;
  const {
    fields: _fields,
    records: _records,
    ...payloadWithoutDataset
  } = fullPayload;
  const datasetIncluded = options.datasetId
    ? options.includeDataset !== false
    : undefined;
  const payload = datasetIncluded === false
    ? payloadWithoutDataset
    : fullPayload;
  const spreadsheetErrorsEncoded = containsSpreadsheetError(payload);
  return {
    schemaVersion: PIVOT_COMPUTATION_TRANSPORT_SCHEMA_VERSION,
    numericBackendId: "number",
    spreadsheetErrorsEncoded,
    ...(options.allocationLimit === undefined ? {} : {allocationLimit: options.allocationLimit}),
    ...(options.datasetId ? { datasetId: options.datasetId } : {}),
    ...(datasetIncluded !== undefined ? { datasetIncluded } : {}),
    ...(options.reuseDatasetOutput ? { datasetOutputCached: true } : {}),
    payload: spreadsheetErrorsEncoded ? encodeTransportValue(payload) : payload,
  };
}

export function executePivotComputationTransportRequest(
  request: PivotComputationTransportRequest,
  datasetCache?: PivotComputationTransportDatasetCache,
): PivotComputationTransportResponse {
  if (
    request.schemaVersion !== PIVOT_COMPUTATION_TRANSPORT_SCHEMA_VERSION
    || request.numericBackendId !== "number"
  ) {
    return {
      ok: false,
      allocatedCells: 0,
      error: {
        name: "PivotComputationTransportError",
        message: "Unsupported PivotTable computation transport request.",
      },
    };
  }

  let tracker: ReturnType<typeof createPivotAllocationTracker> | undefined;
  try {
    tracker = createPivotAllocationTracker(request.allocationLimit);
    const decodedPayload = (request.spreadsheetErrorsEncoded
      ? decodeTransportValue(request.payload, tracker.allocation)
      : request.payload) as Partial<
        Omit<ComputePivotResultInput, "numericBackend">
      >;
    let datasetState: PivotComputationTransportDatasetState | undefined;
    if (request.datasetId) {
      if (request.datasetIncluded === false) {
        datasetState = datasetCache?.get(request.datasetId);
        if (!datasetState) {
          throw new Error(
            `PivotTable transport dataset "${request.datasetId}" is not cached.`,
          );
        }
      } else {
        if (
          !Array.isArray(decodedPayload.fields)
          || !Array.isArray(decodedPayload.records)
        ) {
          throw new Error("PivotTable transport dataset payload is incomplete.");
        }
        datasetState = {
          fields: decodedPayload.fields,
          records: decodedPayload.records,
        };
        datasetCache?.set(request.datasetId, datasetState);
      }
    }
    const input = {
      ...decodedPayload,
      ...(datasetState
        ? {
            fields: datasetState.fields,
            records: datasetState.records,
          }
        : {}),
      numericBackend: numberBackend,
    } as ComputePivotResultInput;
    const job = createPivotComputationJob(
      input,
      {...(datasetState?.sourceMembers ? {sourceMembers: datasetState.sourceMembers} : {}), allocation: tracker.allocation},
    );
    const result = runPivotComputationJobWithOutput(job);
    const hasMaterializedGroupings = hasPivotMaterializedGroupings(input);
    const canOmitDatasetOutput = Boolean(
      request.datasetOutputCached
      && request.datasetIncluded === false
      && datasetState?.sourceMembers
      && !hasMaterializedGroupings,
    );
    if (datasetState && !hasMaterializedGroupings && !datasetState.sourceMembers) {
      datasetState.sourceMembers = result.sourceMembers;
    }
    const outputPayload = canOmitDatasetOutput
      ? {
          definition: result.definition,
          result: result.result,
        }
      : result;
    const spreadsheetErrorsEncoded = containsSpreadsheetError(outputPayload);
    const encodedOutput = spreadsheetErrorsEncoded
      ? encodeTransportValue(outputPayload, tracker.allocation) : outputPayload;
    return {
      ok: true,
      allocatedCells: tracker.used,
      ...(canOmitDatasetOutput ? { datasetOutputOmitted: true } : {}),
      metrics: job.getSnapshot().metrics,
      spreadsheetErrorsEncoded,
      outputPayload: encodedOutput,
    };
  } catch (error) {
    return {
      ok: false,
      allocatedCells: tracker?.used ?? 0,
      error: {
        name: error instanceof Error ? error.name : "Error",
        message: error instanceof Error
          ? error.message
          : "PivotTable computation failed.",
        ...(error instanceof PivotComputationError
          ? { code: error.code }
          : {}),
      },
    };
  }
}

function hasPivotMaterializedGroupings(input: ComputePivotResultInput): boolean {
  return (input.definition.dateGroupings?.length ?? 0) > 0
    || (input.definition.numericGroupings?.length ?? 0) > 0
    || (input.definition.manualGroupings?.length ?? 0) > 0;
}

export function restorePivotComputationTransportResult(
  response: PivotComputationTransportResponse,
): PivotResult {
  return restorePivotComputationTransportOutput(response).result;
}

export function restorePivotComputationTransportOutput(
  response: PivotComputationTransportResponse,
  datasetOutput?: PivotComputationTransportDatasetOutput,
): PivotComputationOutput {
  if (response.ok) {
    const output = (response.spreadsheetErrorsEncoded
      ? decodeTransportValue(response.outputPayload)
      : response.outputPayload) as Partial<PivotComputationOutput>;
    if (response.datasetOutputOmitted) {
      if (!datasetOutput) {
        throw new Error(
          "PivotTable computation response requires cached dataset output.",
        );
      }
      return {
        ...output,
        fields: datasetOutput.fields,
        sourceMembers: datasetOutput.sourceMembers,
      } as PivotComputationOutput;
    }
    return output as PivotComputationOutput;
  }
  if (response.error.name === "PivotComputationError" && response.error.code) {
    throw new PivotComputationError(
      response.error.code,
      response.error.message,
    );
  }
  if (response.error.name === "PivotComputationCanceledError") {
    throw new PivotComputationCanceledError();
  }
  if (response.error.name === "PivotAllocationLimitError") throw new PivotAllocationLimitError();
  const error = new Error(response.error.message);
  error.name = response.error.name;
  throw error;
}
