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

const PIVOT_COMPUTATION_TRANSPORT_SCHEMA_VERSION = 3 as const;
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
  payload: unknown;
}

export interface PivotComputationTransportFailure {
  code?: PivotComputationErrorCode;
  message: string;
  name: string;
}

export type PivotComputationTransportResponse =
  | {
      ok: true;
      metrics: PivotComputationJobMetrics;
      spreadsheetErrorsEncoded: boolean;
      outputPayload: unknown;
    }
  | {
      ok: false;
      error: PivotComputationTransportFailure;
    };

function encodeTransportValue(value: unknown): unknown {
  if (isError(value)) {
    return {
      [SPREADSHEET_ERROR_MARKER]: true,
      type: value.type,
      ...(value.message !== undefined ? { message: value.message } : {}),
    } satisfies EncodedSpreadsheetError;
  }
  if (Array.isArray(value)) {
    return value.map(encodeTransportValue);
  }
  if (value && typeof value === "object") {
    return Object.fromEntries(
      Object.entries(value).map(([key, entry]) => [
        key,
        encodeTransportValue(entry),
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

function decodeTransportValue(value: unknown): unknown {
  if (Array.isArray(value)) {
    return value.map(decodeTransportValue);
  }
  if (value && typeof value === "object") {
    if (isEncodedSpreadsheetError(value)) {
      return new SpreadsheetError(value.type, value.message);
    }
    return Object.fromEntries(
      Object.entries(value).map(([key, entry]) => [
        key,
        decodeTransportValue(entry),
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
): PivotComputationTransportRequest {
  if (input.numericBackend && input.numericBackend.id !== numberBackend.id) {
    throw new Error(
      `Pivot computation transport does not support numeric backend "${input.numericBackend.id}".`,
    );
  }
  const { numericBackend: _numericBackend, ...payload } = input;
  const spreadsheetErrorsEncoded = containsSpreadsheetError(payload);
  return {
    schemaVersion: PIVOT_COMPUTATION_TRANSPORT_SCHEMA_VERSION,
    numericBackendId: "number",
    spreadsheetErrorsEncoded,
    payload: spreadsheetErrorsEncoded ? encodeTransportValue(payload) : payload,
  };
}

export function executePivotComputationTransportRequest(
  request: PivotComputationTransportRequest,
): PivotComputationTransportResponse {
  if (
    request.schemaVersion !== PIVOT_COMPUTATION_TRANSPORT_SCHEMA_VERSION
    || request.numericBackendId !== "number"
  ) {
    return {
      ok: false,
      error: {
        name: "PivotComputationTransportError",
        message: "Unsupported PivotTable computation transport request.",
      },
    };
  }

  try {
    const input = {
      ...((request.spreadsheetErrorsEncoded
        ? decodeTransportValue(request.payload)
        : request.payload) as Omit<ComputePivotResultInput, "numericBackend">),
      numericBackend: numberBackend,
    };
    const job = createPivotComputationJob(input);
    const result = runPivotComputationJobWithOutput(job);
    const spreadsheetErrorsEncoded = containsSpreadsheetError(result);
    return {
      ok: true,
      metrics: job.getSnapshot().metrics,
      spreadsheetErrorsEncoded,
      outputPayload: spreadsheetErrorsEncoded
        ? encodeTransportValue(result)
        : result,
    };
  } catch (error) {
    return {
      ok: false,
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

export function restorePivotComputationTransportResult(
  response: PivotComputationTransportResponse,
): PivotResult {
  return restorePivotComputationTransportOutput(response).result;
}

export function restorePivotComputationTransportOutput(
  response: PivotComputationTransportResponse,
): PivotComputationOutput {
  if (response.ok) {
    return (response.spreadsheetErrorsEncoded
      ? decodeTransportValue(response.outputPayload)
      : response.outputPayload) as PivotComputationOutput;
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
  const error = new Error(response.error.message);
  error.name = response.error.name;
  throw error;
}
