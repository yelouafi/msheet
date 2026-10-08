import type {FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import type {PivotComputationExecutor} from "@msheet/pivot";
import type {WorkbookPreparationScheduler} from "./preparation-scheduler";
import type {WorkbookState} from "./model/workbook";
import {CalculationLimitError, createCalculationBudget, type CalculationLimits} from "./model/calculation-limits";
import {ownData, type Immutable} from "./internal/owned-data";
import {runPivotCalculationPlan, startPivotCalculationPlan, type PivotCalculationPlan} from "./internal/pivot-calculation-plan";
import type {Preparation, BackgroundPreparation} from "./internal/command-coordinator";
import {planDocumentFormulaCalculation} from "./prepare-document-formula-calculation";
import {planWorkbookCandidate} from "./prepare-workbook-candidate";
import type {WorkbookCommandFeedback} from "./command-feedback";
import type {WorkbookCommandEffects} from "./model/command-effects";

type Result = Preparation<WorkbookState, WorkbookCommandFeedback, WorkbookCommandEffects>;

/** Trusted host configuration changes use the same detached calculation and
 * publication queue as authored commands. No registry enters document data.
 * Replaying captured inputs preserves volatile values across extension loading. */
export function prepareFormulaEnvironment(base: Immutable<WorkbookState>, registry: FormulaFunctionRegistryReadView,
  limits: CalculationLimits, executor?: PivotComputationExecutor, schedule?: WorkbookPreparationScheduler):
  Result | BackgroundPreparation<WorkbookState, WorkbookCommandFeedback, WorkbookCommandEffects> {
  function* plan(): PivotCalculationPlan<Result> {
    const budget = createCalculationBudget(limits);
    try {
      const calculated = yield* planDocumentFormulaCalculation(base, registry, limits, budget, base.calculation.formulaEvaluations);
      if (calculated.status !== "prepared") return calculated.status === "rejected"
        ? {status: "rejected", code: calculated.code, message: calculated.message} : {status: "unchanged"};
      const settled = yield* planWorkbookCandidate(base, ownData(calculated.state), registry, limits, new Date(base.evaluation.time), budget);
      // Always own a new root, even for an empty workbook: history must retain
      // the environment change independently of authored/result equality.
      return settled.status === "prepared" ? {status: "prepared", state: ownData({...settled.state})}
        : settled.status === "rejected" ? {status: "rejected", code: settled.code, message: settled.message} : {status: "unchanged"};
    } catch (error) {
      if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
      throw error;
    }
  }
  const preparation = plan();
  if (!executor && !schedule) return runPivotCalculationPlan(preparation);
  let first = preparation.next();
  while (!schedule && !first.done && first.value === undefined) first = preparation.next();
  return first.done ? first.value : {status: "pending", ...startPivotCalculationPlan(preparation, executor, first, undefined, schedule)};
}
