import {pivotCalculationResources, type PivotCalculationCache, type PivotCalculationUsage} from "./pivot-calculation-cache";
import { PivotAllocationLimitError, type PivotComputationExecutor, type PivotComputationOutput } from "@msheet/pivot";
import { CalculationLimitError } from "../model/calculation-limits";
import { ownData } from "../internal/owned-data";
import { restoreDomainData } from "../model/domain-data";
import type { completePivotCalculation } from "./pivot-calculation-completion";
import { completePivotCalculation as complete } from "./pivot-calculation-completion";
import {readPivotExecutorDataset} from "./pivot-executor-dataset";
import {pivotExecutorError} from "./pivot-executor-error";

interface Delivery {
  accept?: (output: PivotComputationOutput) => void;
  reject?: (error: unknown) => void;
}

// A host may ignore cancellation and never settle. Only this cleared relay
// remains attached to its promise, releasing captured calculation data.
function observe(result: Promise<PivotComputationOutput>, delivery: Delivery): void {
  void Promise.resolve(result).then(output => {
    const accept = delivery.accept, reject = delivery.reject;
    delivery.accept = undefined; delivery.reject = undefined;
    try { accept?.(output); } catch (error) { reject?.(error); }
  }, error => {
    const reject = delivery.reject;
    delivery.accept = undefined; delivery.reject = undefined;
    reject?.(pivotExecutorError(error));
  });
}

/** Private computation capability; no live workbook or publication authority.
 * The executor is trusted host policy and receives detached domain inputs. */
export function startPivotCalculation(input: Parameters<typeof completePivotCalculation>[0], executor: PivotComputationExecutor, cache?: PivotCalculationCache) {
  const captured = {...input, source: ownData(input.source), definition: ownData(input.definition)};
  const reused = cache?.read(captured);
  if (reused) return Object.freeze({result: Promise.resolve(reused), cancel() {}});
  const remaining = cache ? Object.fromEntries(pivotCalculationResources.map(resource => [resource, captured.budget.remaining(resource)])) as PivotCalculationUsage : undefined;
  const source = executor.acceptsImmutableDataset === true ? readPivotExecutorDataset(captured.source) : restoreDomainData(captured.source);
  const definition = restoreDomainData(captured.definition);
  const allocationLimit = input.budget.remaining("maxMaterializedCells");
  let execution: ReturnType<PivotComputationExecutor["execute"]>;
  try {
    execution = executor.execute({fields: source.fields, records: source.records, definition, locale: captured.locale, numericBackend: captured.numericBackend}, {allocationLimit});
  } catch (error) {throw error instanceof PivotAllocationLimitError ? new CalculationLimitError("maxMaterializedCells") : pivotExecutorError(error);}
  const delivery: Delivery = {};
  let settled = false;
  const result = new Promise<ReturnType<typeof complete>>((resolve, reject) => {
    delivery.reject = error => {
      settled = true;
      reject(error instanceof PivotAllocationLimitError ? new CalculationLimitError("maxMaterializedCells") : error);
    };
    delivery.accept = output => {
      settled = true;
      const used = execution.allocatedCells;
      if (typeof used !== "number" || !Number.isSafeInteger(used) || used < 0 || used > allocationLimit) {
        throw new TypeError("Invalid Pivot executor allocation accounting.");
      }
      captured.budget.charge("maxMaterializedCells", used);
      const value = complete(captured, output);
      if (cache && remaining) cache.retain(value, Object.fromEntries(pivotCalculationResources.map(resource =>
        [resource, remaining[resource] - captured.budget.remaining(resource)])) as PivotCalculationUsage);
      resolve(value);
    };
  });
  observe(execution.result, delivery);
  return Object.freeze({result, cancel() {
    if (settled) return;
    settled = true;
    const reject = delivery.reject;
    delivery.accept = undefined; delivery.reject = undefined;
    reject?.(new Error("Pivot calculation cancelled."));
    // Cancellation is best effort at the host; local settlement is immediate.
    try {execution.cancel();} catch { /* Late data remain detached and ignored. */ }
  }});
}
