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

const UNMETERED = Number.MAX_SAFE_INTEGER;

/** Accounting for file-proportional work (decoding, catalogs, ownership and
 * agreement checks, encoding). That work is bounded by the byte cap on the
 * stored document, not by calculation limits, so nothing is ever exhausted. */
export function createUnmeteredBudget(): CalculationBudget {
  return Object.freeze({
    remaining: () => UNMETERED,
    charge: (_limit: CumulativeCalculationLimit, amount: number) => {
      if (!Number.isSafeInteger(amount) || amount < 0) throw new TypeError("Invalid calculation resource charge.");
    },
  });
}

/** Document loading budget: charges are unmetered except inside `isolate`, which
 * gives one single computation (a formula evaluation, a format read) a fresh
 * budget with the full per-command limits. Any computation admitted by an edit
 * therefore fits on load, while a hostile single computation is still stopped.
 * A limit hit inside a scope is rethrown when the scope ends, even if the
 * evaluator swallowed the original error. Root orchestration only; features
 * receive it as an ordinary CalculationBudget. */
export interface ComputationScopedBudget extends CalculationBudget {
  /** One computation's budget, re-enterable: charges made inside any `run` call
   * accumulate against the same fresh limits. A limit hit inside is rethrown at
   * the end of that `run`, even if the computation swallowed it. */
  beginComputation(): <T>(computation: () => T) => T;
  isolate<T>(computation: () => T): T;
}

export function createComputationScopedBudget(limits: CalculationLimits): ComputationScopedBudget {
  const unmetered = createUnmeteredBudget();
  const scopes: CalculationBudget[] = [];
  const active = () => scopes[scopes.length - 1] ?? unmetered;
  function beginComputation() {
    const scope = createCalculationBudget(limits);
    let failure: CalculationLimitError | undefined;
    const metered: CalculationBudget = Object.freeze({
      remaining: scope.remaining,
      charge(limit: CumulativeCalculationLimit, amount: number) {
        try { scope.charge(limit, amount); }
        catch (error) { if (error instanceof CalculationLimitError) failure ??= error; throw error; }
      },
    });
    return <T>(computation: () => T): T => {
      scopes.push(metered);
      try {
        const result = computation();
        if (failure) throw failure;
        return result;
      } finally { scopes.pop(); }
    };
  }
  return Object.freeze({
    remaining: (limit: CumulativeCalculationLimit) => active().remaining(limit),
    charge: (limit: CumulativeCalculationLimit, amount: number) => active().charge(limit, amount),
    beginComputation,
    isolate: <T>(computation: () => T): T => beginComputation()(computation),
  });
}

/** Run one single computation in its own scope when the budget provides them;
 * edit budgets are cumulative per command and run it unchanged. */
export function isolateComputation<T>(budget: CalculationBudget, computation: () => T): T {
  return "isolate" in budget ? (budget as ComputationScopedBudget).isolate(computation) : computation();
}

/** A re-enterable scope for work that interleaves with yields (see
 * `beginComputation`); identity on cumulative edit budgets. */
export function beginComputation(budget: CalculationBudget): <T>(computation: () => T) => T {
  return "beginComputation" in budget ? (budget as ComputationScopedBudget).beginComputation() : computation => computation();
}

/** One captured computation (such as a Pivot calculation) that is suspended and
 * resumed by the host: every charge it makes accumulates against one fresh set
 * of per-command limits when loading a document; identity on edit budgets. */
export function isolatedComputationBudget(budget: CalculationBudget): CalculationBudget {
  if (!("beginComputation" in budget)) return budget;
  const run = (budget as ComputationScopedBudget).beginComputation();
  return Object.freeze({
    remaining: (limit: CumulativeCalculationLimit) => run(() => budget.remaining(limit)),
    charge: (limit: CumulativeCalculationLimit, amount: number) => run(() => budget.charge(limit, amount)),
  });
}
