/** Limits are applied per unit of work. `maxCellReads`, `maxExpressionSteps`, `maxMaterializedCells`,
 * `maxArrayCells` and the `maxFormulaEvaluations` charged for names and dynamic references apply to ONE
 * cell formula: a formula that exceeds one shows #CALC!, whatever else the command does. The cumulative
 * command budget meters only the remaining non-formula command work (validation scans, structural table edits,
 * remove-duplicates, write validation, moving conditional formats). A Pivot calculation and a format read are one
 * computation each, with the same per-computation limits. `maxDependencyEdges` and
 * `maxDynamicDepth` reject a command and a load alike. */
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

/** `scope` says whose budget ran out: one cell formula's own scope ("formula", the only origin that may become
 * a #CALC! result) or the command's cumulative budget ("command", always a refusal of the command). */
export class CalculationLimitError extends Error {
  constructor(readonly limit: keyof CalculationLimits, readonly scope: "formula" | "command" = "command") { super(`Calculation limit exceeded: ${limit}`); }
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
export function createCalculationBudget(limits: CalculationLimits, scope: "formula" | "command" = "command"): CalculationBudget {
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
      if (amount > remaining[limit]) { failure = new CalculationLimitError(limit, scope); throw failure; }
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

/** Calculation budget: charges outside a formula go to `outer` (unmetered for load and import, the command's
 * cumulative budget for live commands), while `isolate` and `beginComputation` give one single computation (a
 * cell formula evaluation, a format read) a fresh budget with the full limits. Whatever a formula
 * is charged never reaches `outer`, so a command is never refused for the total cost of its formulas. A limit
 * hit inside a scope is rethrown when the scope ends, even if the evaluator swallowed the original error; its
 * `scope` is "formula", while `outer` failures are "command" and are never converted to a result. Root
 * orchestration only; features receive it as an ordinary CalculationBudget. */
export interface ComputationScopedBudget extends CalculationBudget {
  /** Present when the host asks for a report of the formulas that exceeded a limit (load and import). It only
   * reports: a formula over a limit shows #CALC! whether or not it exists (see FormulaLimitLedger). */
  readonly formulaLimits: FormulaLimitLedger | undefined;
  /** One computation's budget, re-enterable: charges made inside any `run` call
   * accumulate against the same fresh limits. A limit hit inside is rethrown at
   * the end of that `run`, even if the computation swallowed it. */
  beginComputation(): <T>(computation: () => T) => T;
  isolate<T>(computation: () => T): T;
}

/** The runtime's own record of which cell formulas exceeded a calculation limit during a load: those
 * cells show #CALC!, but an ordinary #CALC! (an empty FILTER) is never in it. Each evaluation of a
 * formula settles its entry, so the last evaluation wins; values are never scanned. */
export interface FormulaLimitLedger {
  settle(sheetId: string, row: number, col: number, exceeded: boolean): void;
  /** Distinct addresses currently recorded, row-major per sheet. */
  addresses(sheetId: string): readonly {readonly row: number; readonly col: number}[];
  count(): number;
}

export function createFormulaLimitLedger(): FormulaLimitLedger {
  const bySheet = new Map<string, Map<string, {row: number; col: number}>>();
  let count = 0;
  return Object.freeze({
    settle(sheetId: string, row: number, col: number, exceeded: boolean) {
      let cells = bySheet.get(sheetId);
      const key = `${row},${col}`;
      if (exceeded) {
        if (!cells) bySheet.set(sheetId, cells = new Map());
        if (!cells.has(key)) { cells.set(key, {row, col}); count++; }
      } else if (cells?.delete(key)) count--;
    },
    addresses: (sheetId: string) => [...bySheet.get(sheetId)?.values() ?? []].sort((a, b) => a.row - b.row || a.col - b.col),
    count: () => count,
  });
}

export function createComputationScopedBudget(limits: CalculationLimits,
  options: {readonly outer: CalculationBudget; readonly ledger?: boolean}): ComputationScopedBudget {
  const formulaLimits = options.ledger ? createFormulaLimitLedger() : undefined;
  const outer = options.outer;
  const scopes: CalculationBudget[] = [];
  const active = () => scopes[scopes.length - 1] ?? outer;
  function beginComputation() {
    const scope = createCalculationBudget(limits, "formula");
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
    formulaLimits,
    remaining: (limit: CumulativeCalculationLimit) => active().remaining(limit),
    charge: (limit: CumulativeCalculationLimit, amount: number) => active().charge(limit, amount),
    beginComputation,
    isolate: <T>(computation: () => T): T => beginComputation()(computation),
  });
}

/** The budget of a document load or import: nothing outside a formula is metered. */
export function createLoadBudget(limits: CalculationLimits): ComputationScopedBudget {
  return createComputationScopedBudget(limits, {outer: createUnmeteredBudget(), ledger: true});
}

/** The budget of a live command: formulas are scoped, other command work charges the cumulative budget. */
export function createCommandBudget(limits: CalculationLimits): ComputationScopedBudget {
  return createComputationScopedBudget(limits, {outer: createCalculationBudget(limits)});
}

export function isScopedBudget(budget: CalculationBudget): budget is ComputationScopedBudget {
  return "beginComputation" in budget;
}

/** Run one cell formula's evaluation in its own scope with the full limits, whatever the context. */
export function isolateFormula<T>(budget: ComputationScopedBudget, computation: () => T): T {
  return budget.isolate(computation);
}

/** A re-enterable formula scope for evaluation that interleaves with yields (see `beginComputation`). */
export function beginFormulaComputation(budget: ComputationScopedBudget): <T>(computation: () => T) => T {
  return budget.beginComputation();
}

/** Run one single non-formula computation (a format read) in its own scope with the full limits, live or on load,
 * so a command is never refused for the total cost of its computations, only for one over its own limit. A plain
 * budget (never a calculation input) runs it unchanged. */
export function isolateComputation<T>(budget: CalculationBudget, computation: () => T): T {
  return isScopedBudget(budget) ? budget.isolate(computation) : computation();
}

/** One captured computation (such as a Pivot calculation) that is suspended and
 * resumed by the host: every charge it makes accumulates against one fresh set of limits, live or on load. */
export function isolatedComputationBudget(budget: CalculationBudget): CalculationBudget {
  if (!isScopedBudget(budget)) return budget;
  const run = budget.beginComputation();
  return Object.freeze({
    remaining: (limit: CumulativeCalculationLimit) => run(() => budget.remaining(limit)),
    charge: (limit: CumulativeCalculationLimit, amount: number) => run(() => budget.charge(limit, amount)),
  });
}

/** The load's resource-error report, present on load and import only (see ComputationScopedBudget). */
export function formulaLimitLedger(budget: CalculationBudget): FormulaLimitLedger | undefined {
  return "formulaLimits" in budget ? (budget as ComputationScopedBudget).formulaLimits : undefined;
}
