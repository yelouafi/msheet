export interface CalculationLimits {
  readonly maxFormulaEvaluations: number;
  readonly maxExpressionSteps: number;
  readonly maxMaterializedCells: number;
  readonly maxArrayCells: number;
  readonly maxCellReads: number;
  readonly maxDependencyEdges: number;
  readonly maxDynamicDepth: number;
}

export const DEFAULT_CALCULATION_LIMITS: CalculationLimits = Object.freeze({
  maxFormulaEvaluations: 1_000_000, maxMaterializedCells: 10_000_000,
  maxExpressionSteps: 10_000_000,
  maxArrayCells: 1_000_000, maxCellReads: 5_000_000,
  maxDependencyEdges: 1_000_000, maxDynamicDepth: 128,
});

export class CalculationLimitError extends Error {
  constructor(readonly limit: keyof CalculationLimits) { super(`Calculation limit exceeded: ${limit}`); }
}

export function resolveCalculationLimits(input: Partial<CalculationLimits> = {}): CalculationLimits {
  const result = { ...DEFAULT_CALCULATION_LIMITS };
  for (const [key, value] of Object.entries(input)) {
    if (!Object.hasOwn(result, key)) throw new TypeError(`Unknown calculation limit: ${key}`);
    if (value === undefined) continue;
    if (!Number.isSafeInteger(value) || value < 1) throw new TypeError(`Calculation limit must be a positive safe integer: ${key}`);
    Object.assign(result, { [key]: value });
  }
  return Object.freeze(result);
}

export type CumulativeCalculationLimit = "maxCellReads" | "maxDependencyEdges" | "maxFormulaEvaluations" | "maxMaterializedCells" | "maxExpressionSteps";
export interface CalculationBudget {
  remaining(limit: CumulativeCalculationLimit): number;
  charge(limit: CumulativeCalculationLimit, amount: number): void;
}

/** Command-scoped accounting only. No workbook state, mutation, or publication
 * authority is available through this capability. Never installed in a version. */
export function createCalculationBudget(limits: CalculationLimits): CalculationBudget {
  const remaining = {
    maxCellReads: limits.maxCellReads, maxDependencyEdges: limits.maxDependencyEdges,
    maxFormulaEvaluations: limits.maxFormulaEvaluations, maxMaterializedCells: limits.maxMaterializedCells,
    maxExpressionSteps: limits.maxExpressionSteps,
  };
  let failure: CalculationLimitError | undefined;
  return Object.freeze({
    remaining: (limit: CumulativeCalculationLimit) => remaining[limit],
    charge: (limit: CumulativeCalculationLimit, amount: number) => {
      if (failure) throw failure;
      if (!Number.isSafeInteger(amount) || amount < 0) throw new TypeError("Invalid calculation resource charge.");
      if (amount > remaining[limit]) { failure = new CalculationLimitError(limit); throw failure; }
      remaining[limit] -= amount;
    },
  });
}
