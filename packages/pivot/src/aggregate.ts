import {
  createPivotComputationJob,
  runPivotComputationJob,
  runPivotComputationJobWithOutput,
  type PivotComputationOutput,
  type CreatePivotComputationJobOptions,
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
  options: CreatePivotComputationJobOptions = {},
): PivotResult {
  return runPivotComputationJob(createPivotComputationJob(input, options));
}

export function computePivotOutput(
  input: ComputePivotResultInput,
  options: CreatePivotComputationJobOptions = {},
): PivotComputationOutput {
  return runPivotComputationJobWithOutput(createPivotComputationJob(input, options));
}
