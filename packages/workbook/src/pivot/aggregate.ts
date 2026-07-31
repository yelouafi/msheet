import {
  createPivotComputationJob,
  runPivotComputationJob,
  runPivotComputationJobWithOutput,
  type PivotComputationOutput,
} from "./computation-job";
import type {
  ComputePivotResultInput,
  PivotResult,
} from "./types";

/**
 * Computes a PivotTable result through the host-neutral computation job.
 *
 * This remains synchronous for the existing workbook façade. Hosts that need
 * cooperative or off-thread execution can drive `createPivotComputationJob`
 * directly.
 */
export function computePivotResult(
  input: ComputePivotResultInput,
): PivotResult {
  return runPivotComputationJob(createPivotComputationJob(input));
}

export function computePivotOutput(
  input: ComputePivotResultInput,
): PivotComputationOutput {
  return runPivotComputationJobWithOutput(createPivotComputationJob(input));
}
