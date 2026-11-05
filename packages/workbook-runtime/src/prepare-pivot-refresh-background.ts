import {captureEvaluationClock} from "@msheet/core/temporal";
import type {WorkbookCommandEffects} from "./model/command-effects";
import type {WorkbookPreparationScheduler} from "./preparation-scheduler";
import type {PivotComputationExecutor} from "@msheet/pivot";
import type {FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import type {WorkbookCommand} from "./commands";
import type {Immutable} from "./internal/owned-data";
import type {Version} from "./internal/version-store";
import type {BackgroundPreparation, Preparation} from "./internal/command-coordinator";
import {startPivotCalculationPlan} from "./internal/pivot-calculation-plan";
import {createPivotCalculationCache} from "./features/pivot-calculation-cache";
import {CalculationLimitError, createCommandBudget, type CalculationLimits} from "./model/calculation-limits";
import type {WorkbookState} from "./model/workbook";
import type {WorkbookCommandFeedback} from "./command-feedback";
import {planWorkbookCommand} from "./prepare-command";

type Result = Preparation<WorkbookState, WorkbookCommandFeedback, WorkbookCommandEffects>;
type Pending = BackgroundPreparation<WorkbookState, WorkbookCommandFeedback, WorkbookCommandEffects>;

/** Refresh intent selects report identities, not a previously authored state.
 * Re-prepare on the current version while these reports have not been deleted,
 * rebound or refreshed by another command. Placement and all downstream owners
 * are always checked anew. Every attempt shares one command resource budget. */
export function preparePivotRefreshBackground(initialBase: Version<WorkbookState>,
  command: Immutable<Extract<WorkbookCommand, {kind: "pivot.refresh"}>>,
  registry: FormulaFunctionRegistryReadView, limits: CalculationLimits, executor: PivotComputationExecutor | undefined, schedule?: WorkbookPreparationScheduler): Result | Pending {
  const budget = createCommandBudget(limits), clock = captureEvaluationClock(new Date()), cache = createPivotCalculationCache();
  let owners: {id: string; sourceId: string; resultRevision: number | undefined}[] | undefined;
  const prepare = (base: Version<WorkbookState>): Result | Pending => {
    try {
      if (owners) for (const owner of owners) {
        budget.charge("maxCellReads", 1);
        const pivot = base.state.document.pivotTables[owner.id];
        if (!pivot || pivot.sourceId !== owner.sourceId || base.state.calculation.pivots[owner.id]?.resultRevision !== owner.resultRevision)
          return {status: "rejected", code: "stale", message: "The requested PivotTable changed while its refresh was running."};
      }
      const plan = planWorkbookCommand(base, command, registry, limits, clock, budget);
      let first = plan.next();
      while (!schedule && !first.done && first.value === undefined) first = plan.next();
      if (first.done) return first.value;
      // Initial validation has established these report identities before the
      // first computation is yielded. Retain scalars, not the original version.
      owners ??= [...new Set(command.pivotIds)].map(id => ({id, sourceId: base.state.document.pivotTables[id].sourceId,
        resultRevision: base.state.calculation.pivots[id]?.resultRevision}));
      return {status: "pending", ...startPivotCalculationPlan(plan, executor, first, cache, schedule), reprepare: prepare};
    } catch (error) {
      if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
      throw error;
    }
  };
  return prepare(initialBase);
}
