import type {PivotCalculationCache} from "../features/pivot-calculation-cache";
import type { PivotComputationExecutor } from "@msheet/pivot";
import { preparePivotCalculation } from "../features/pivot-calculation";
import { startPivotCalculation } from "../features/pivot-calculation-task";
import {startPreparationPause} from "./preparation-pause";
import type {WorkbookPreparationScheduler} from "../preparation-scheduler";

export type PivotCalculationPlan<Result> = Generator<Parameters<typeof startPivotCalculation>[0] | void, Result, ReturnType<typeof preparePivotCalculation>>;

/** The same orchestration can run inline or pause at a captured computation
 * or a void calculation checkpoint. No yielded value grants publication authority. */
export function runPivotCalculationPlan<Result>(plan: PivotCalculationPlan<Result>): Result {
  let step = plan.next();
  while (!step.done) {
    if (step.value === undefined) {step = plan.next(); continue;}
    let calculated: ReturnType<typeof preparePivotCalculation>;
    try {calculated = preparePivotCalculation(step.value);}
    catch (error) {step = plan.throw(error); continue;}
    step = plan.next(calculated);
  }
  return step.value;
}

/** Sequential execution preserves shared-budget accounting and deterministic
 * recoverable-failure order. Cancellation stops all later plan steps. */
export function startPivotCalculationPlan<Result>(plan: PivotCalculationPlan<Result>, executor: PivotComputationExecutor | undefined,
  initial?: IteratorResult<Parameters<typeof startPivotCalculation>[0] | void, Result>, cache?: PivotCalculationCache,
  schedule?: WorkbookPreparationScheduler) {
  let cancelled = false;
  let active: {cancel(): void} | undefined;
  const result = (async () => {
    try {
      let step = initial ?? plan.next();
      while (!step.done) {
        if (cancelled) throw new Error("Pivot calculation cancelled.");
        if (step.value === undefined) {
          if (schedule) {
            const scheduled = schedule();
            // A host may cancel from inside its own scheduler, before any relay
            // exists to observe it; never wait on a pause nobody can cancel.
            if (cancelled) throw new Error("Workbook preparation canceled.");
            if (scheduled) {
              const pause = startPreparationPause(() => scheduled);
              active = pause;
              try {await pause.result;} finally {active = undefined;}
            }
            if (cancelled) throw new Error("Workbook preparation canceled.");
          }
          step = plan.next(); continue;
        }
        let calculated: ReturnType<typeof preparePivotCalculation>;
        try {
          if (executor) {
            const computation = startPivotCalculation(step.value, executor, cache);
            active = computation;
            calculated = await computation.result;
          } else calculated = preparePivotCalculation(step.value);
        } catch (error) {
          if (cancelled) throw error;
          step = plan.throw(error); continue;
        } finally {active = undefined;}
        if (cancelled) throw new Error("Pivot calculation cancelled.");
        step = plan.next(calculated);
      }
      return step.value;
    } finally {
      // Close suspended generators on cancellation or unexpected failure.
      plan.return(undefined as Result);
    }
  })();
  return Object.freeze({result, cancel() {cancelled = true; active?.cancel();}});
}

/** Batch fine-grained plan steps by work, while always yielding at phase boundaries. */
export async function runWorkbookOpenPlan<Result>(create: (progress: (phase: string) => void) => PivotCalculationPlan<Result>,
  checkpoints: import("../preparation-scheduler").WorkbookOpenCheckpoints): Promise<Result> {
  let phaseChanged = false, work = 0;
  const plan = create(phase => {phaseChanged = true; checkpoints.onProgress?.(phase);});
  return startPivotCalculationPlan(plan, undefined, undefined, undefined, () => {
    if (phaseChanged || ++work % 128 === 0) {
      phaseChanged = false;
      return checkpoints.yieldControl?.();
    }
  }).result;
}
