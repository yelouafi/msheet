import {orderPivotRefreshIds} from "./features/pivot-refresh-order";
import {readEnvironmentNumeric} from "./formula-environment";
import { PivotSourceResolutionError } from "@msheet/pivot";
import type { FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import type { Preparation } from "./internal/command-coordinator";
import { equalData } from "./internal/equal-data";
import { ownData, type Immutable } from "./internal/owned-data";
import { CalculationLimitError, type CalculationBudget, type CalculationLimits } from "./model/calculation-limits";
import type { WorkbookState } from "./model/workbook";
import { captureCandidatePivotSource, planPivotRefreshAttempts, preparePivotRefreshFromAttempts, type RetainedPivotSources } from "./prepare-pivot-refresh";
import {planPivotRefreshInstallation} from "./prepare-pivot-installation";
import { prepareCandidatePivotOrder } from "./prepare-pivot-order";
import { runPivotCalculationPlan, type PivotCalculationPlan } from "./internal/pivot-calculation-plan";

/** Settle refreshed results against the formulas derived from those results.
 * The incoming candidate must already contain its command's initial formula
 * calculation. Every pass is private, shares one budget/time, and derives
 * result revisions from commandBase. No intermediate version publishes. */
export function prepareSettledPivotRefresh(
  ...args: Parameters<typeof planSettledPivotRefresh>
): Preparation<WorkbookState> {
  return runPivotCalculationPlan(planSettledPivotRefresh(...args));
}

export function* planSettledPivotRefresh(
  commandBase: Immutable<WorkbookState>,
  candidate: Immutable<WorkbookState>,
  refreshIds: readonly string[],
  registry: FormulaFunctionRegistryReadView,
  limits: CalculationLimits,
  now: Date,
  budget: CalculationBudget,
  retainedSources: RetainedPivotSources = {},
  options: {readonly replaySeeds?: boolean} = {},
): PivotCalculationPlan<Preparation<WorkbookState>> {
  const ids = orderPivotRefreshIds(candidate.document.pivotTables, candidate.document.sheetOrder, refreshIds, budget);
  const liveIds = ids.filter(id => !Object.hasOwn(retainedSources, id));
  if (!ids.length) return {status: "prepared", state: candidate};
  let current = candidate;
  try {
    for (let pass = 0; pass < limits.maxDynamicDepth; pass++) {
      budget.charge("maxDependencyEdges", 1);
      const attempts = yield* planPivotRefreshAttempts(current, ids, budget, retainedSources, readEnvironmentNumeric(registry));
      if (attempts.status === "rejected") return attempts;
      const proposal = preparePivotRefreshFromAttempts(current, attempts, ids);
      if (proposal.status === "rejected") {
        if (["calculationLimit", "missingPivot", "missingPivotSource", "missingTable", "missingSheet", "missingDestinationSheet"].includes(proposal.code)) return proposal;
        const dependencies = prepareCandidatePivotOrder(current, liveIds, budget);
        const order = dependencies.status === "prepared" ? dependencies.order : dependencies.readyOrder;
        let progressed = false;
        // Try every successful computation together first: a failed independent
        // source must not prevent siblings from exchanging occupied extents.
        // Prefixes then permit upstream repairs. Every partial pass stays private.
        const groups = [ids.filter(id => attempts.results[id])];
        for (let count = 1; count <= order.length && count < ids.length; count++) groups.push(order.slice(0, count));
        for (const group of groups) {
          if (!group.length || group.length === ids.length) continue;
          const partial = preparePivotRefreshFromAttempts(current, attempts, group);
          if (partial.status === "rejected") {
            if (partial.code === "calculationLimit") return partial;
            continue;
          }
          const changes = Object.entries(partial.results).some(([id, result]) => {
            const previous = current.calculation.pivots[id];
            if (!previous) return true;
            const {sourceRevision: _source, resultRevision: _result, ...data} = previous;
            return !equalData(data, result);
          });
          if (!changes) continue;
          const installed = (yield* planPivotRefreshInstallation(commandBase, current, partial, registry, limits, now, budget, options));
          if (installed.status !== "prepared") return installed;
          current = ownData(installed.state); progressed = true; break;
        }
        if (progressed) continue;
        return proposal;
      }
      const installed = (yield* planPivotRefreshInstallation(commandBase, current, proposal, registry, limits, now, budget, options));
      if (installed.status !== "prepared") return installed;
      const next = ownData(installed.state);
      const sources = new Map<string, ReturnType<typeof captureCandidatePivotSource>>();
      let settled = true;
      for (const id of ids) {
        if (Object.hasOwn(retainedSources, id)) continue;
        const sourceId = next.document.pivotTables[id].sourceId;
        let captured = sources.get(sourceId);
        if (!captured) {
          try {captured = captureCandidatePivotSource(next, sourceId, budget); sources.set(sourceId, captured);}
          catch (error) {
            if (!(error instanceof PivotSourceResolutionError)) throw error;
            settled = false; continue;
          }
        }
        if (!equalData(captured, proposal.results[id].sourceSnapshot)) settled = false;
      }
      if (settled) {
        // A numeric fixed point is insufficient: cyclic authored dependencies
        // remain invalid even when their current values happen to agree.
        const dependencies = prepareCandidatePivotOrder(next, liveIds, budget);
        if (dependencies.status === "rejected") return dependencies;
        return {status: "prepared", state: next};
      }
      current = next;
    }
    const dependencies = prepareCandidatePivotOrder(current, liveIds, budget);
    if (dependencies.status === "rejected") return dependencies;
    return {status: "rejected", code: "pivotCalculationDidNotSettle", message: "Pivot calculation did not settle within the command limit."};
  } catch (error) {
    if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
    if (error instanceof PivotSourceResolutionError) return {status: "rejected", code: error.code, message: error.message};
    throw error;
  }
}
