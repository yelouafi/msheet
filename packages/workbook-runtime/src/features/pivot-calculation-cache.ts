import {ownData} from "../internal/owned-data";
import type {CalculationBudget, CumulativeCalculationLimit} from "../model/calculation-limits";
import type {completePivotCalculation} from "./pivot-calculation-completion";

type Input = Parameters<typeof completePivotCalculation>[0];
type Result = ReturnType<typeof completePivotCalculation>;
export const pivotCalculationResources = ["maxCellReads", "maxDependencyEdges", "maxFormulaEvaluations", "maxMaterializedCells", "maxExpressionSteps"] as const satisfies readonly CumulativeCalculationLimit[];
export type PivotCalculationUsage = Readonly<Record<CumulativeCalculationLimit, number>>;

/** Compare only owned computation inputs, charging every inspected field and
 * string. Identical immutable branches need no traversal. No workbook diff. */
export function matchesPivotCalculationData(left: unknown, right: unknown, budget: CalculationBudget): boolean {
  budget.charge("maxExpressionSteps", 1);
  if (typeof left === "string" && typeof right === "string") {
    budget.charge("maxExpressionSteps", Math.max(left.length, right.length));
    return left === right;
  }
  if (Object.is(left, right)) return true;
  if (!left || !right || typeof left !== "object" || typeof right !== "object") return false;
  if (Array.isArray(left) !== Array.isArray(right)) return false;
  if (Array.isArray(left) && Array.isArray(right) && left.length !== right.length) return false;
  const a = left as Record<string, unknown>, b = right as Record<string, unknown>;
  for (const key in a) if (Object.hasOwn(a, key)) {
    budget.charge("maxExpressionSteps", key.length + 1);
    if (!Object.hasOwn(b, key) || !matchesPivotCalculationData(a[key], b[key], budget)) return false;
  }
  for (const key in b) if (Object.hasOwn(b, key)) {
    budget.charge("maxExpressionSteps", key.length + 1);
    if (!Object.hasOwn(a, key)) return false;
  }
  return true;
}

/** A command-local bounded cache of already validated completed computations.
 * It never caches preparation, placement, publication or host-returned identity.
 * Reuse retains the original logical allocation accounting in the shared budget. */
export function createPivotCalculationCache() {
  const entries: {value: Result; usage: PivotCalculationUsage}[] = [];
  return Object.freeze({
    read(input: Input): Result | undefined {
      for (const entry of entries) {
        const value = entry.value;
        if (value.locale !== input.locale || !matchesPivotCalculationData(value.definitionSnapshot, input.definition, input.budget)
          || !matchesPivotCalculationData(value.sourceSnapshot.fields, input.source.fields, input.budget)
          || !matchesPivotCalculationData(value.sourceSnapshot.records, input.source.records, input.budget)) continue;
        for (const resource of pivotCalculationResources) input.budget.charge(resource, entry.usage[resource]);
        return ownData({...value, sourceSnapshot: input.source, definitionSnapshot: input.definition, locale: input.locale});
      }
      return undefined;
    },
    retain(value: Result, usage: PivotCalculationUsage): void {
      entries.unshift({value, usage: ownData(usage)});
      if (entries.length > 8) entries.pop();
    },
  });
}
export type PivotCalculationCache = ReturnType<typeof createPivotCalculationCache>;
