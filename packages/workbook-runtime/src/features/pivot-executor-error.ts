import {PivotAllocationLimitError, PivotComputationError} from "@msheet/pivot";

/** A failure reported by the host executor, distinct from runtime preparation errors. */
export class PivotExecutorError extends Error {}

export function pivotExecutorError(error: unknown): unknown {
  if (error instanceof PivotAllocationLimitError || error instanceof PivotComputationError) return error;
  return new PivotExecutorError(error instanceof Error ? error.message : String(error));
}
