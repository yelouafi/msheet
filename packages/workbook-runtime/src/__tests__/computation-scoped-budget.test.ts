import {describe, expect, it} from "vitest";
import {CalculationLimitError, createCalculationBudget, createComputationScopedBudget, createUnmeteredBudget, isolatedComputationBudget, isolateComputation,
  resolveCalculationLimits} from "../model/calculation-limits";

const limits = resolveCalculationLimits({maxCellReads: 10, maxMaterializedCells: 10, maxExpressionSteps: 10, maxFormulaEvaluations: 10, maxDependencyEdges: 10});

describe("unmetered budget", () => {
  it("never runs out but still rejects malformed charges", () => {
    const budget = createUnmeteredBudget();
    budget.charge("maxCellReads", Number.MAX_SAFE_INTEGER);
    budget.charge("maxCellReads", Number.MAX_SAFE_INTEGER);
    expect(budget.remaining("maxCellReads")).toBe(Number.MAX_SAFE_INTEGER);
    for (const amount of [-1, 1.5, Number.NaN, Number.MAX_SAFE_INTEGER + 1]) {
      expect(() => budget.charge("maxCellReads", amount)).toThrow(TypeError);
    }
    budget.charge("maxCellReads", 0);
  });
});

describe("computation scoped budget", () => {
  it("meters nothing outside a computation and the full limits inside each one", () => {
    const budget = createComputationScopedBudget(limits);
    budget.charge("maxCellReads", 1_000_000);
    expect(budget.remaining("maxCellReads")).toBe(Number.MAX_SAFE_INTEGER);
    for (let round = 0; round < 3; round++) {
      isolateComputation(budget, () => {
        expect(budget.remaining("maxCellReads")).toBe(10);
        budget.charge("maxCellReads", 10);
        expect(budget.remaining("maxCellReads")).toBe(0);
      });
    }
    expect(budget.remaining("maxCellReads")).toBe(Number.MAX_SAFE_INTEGER);
  });

  it("fails a computation that exceeds any limit and leaves the next one unaffected", () => {
    const budget = createComputationScopedBudget(limits);
    for (const limit of ["maxCellReads", "maxMaterializedCells", "maxExpressionSteps", "maxFormulaEvaluations", "maxDependencyEdges"] as const) {
      expect(() => isolateComputation(budget, () => budget.charge(limit, 11))).toThrow(new CalculationLimitError(limit));
    }
    expect(isolateComputation(budget, () => {budget.charge("maxCellReads", 10); return "fits";})).toBe("fits");
  });

  it("rethrows a limit hit inside the computation even when the computation swallowed it", () => {
    const budget = createComputationScopedBudget(limits);
    expect(() => isolateComputation(budget, () => {
      try {budget.charge("maxExpressionSteps", 11);} catch {/* an evaluator turning errors into values */}
      return "swallowed";
    })).toThrow(new CalculationLimitError("maxExpressionSteps"));
    expect(budget.remaining("maxExpressionSteps")).toBe(Number.MAX_SAFE_INTEGER);
  });

  it("gives nested computations their own scope and restores the outer one", () => {
    const budget = createComputationScopedBudget(limits);
    const outer = isolateComputation(budget, () => {
      budget.charge("maxCellReads", 6);
      isolateComputation(budget, () => {
        expect(budget.remaining("maxCellReads")).toBe(10);
        budget.charge("maxCellReads", 10);
      });
      return budget.remaining("maxCellReads");
    });
    expect(outer).toBe(4);
  });

  it("leaves the scope after a computation throws something else", () => {
    const budget = createComputationScopedBudget(limits);
    expect(() => isolateComputation(budget, () => {throw new RangeError("boom");})).toThrow(RangeError);
    expect(budget.remaining("maxCellReads")).toBe(Number.MAX_SAFE_INTEGER);
  });

  it("runs a computation directly on an ordinary cumulative budget", () => {
    const budget = createCalculationBudget(limits);
    isolateComputation(budget, () => budget.charge("maxCellReads", 6));
    expect(budget.remaining("maxCellReads")).toBe(4);
    expect(() => isolateComputation(budget, () => budget.charge("maxCellReads", 5))).toThrow(CalculationLimitError);
  });
});

describe("isolated computation budget", () => {
  it("gives a suspended computation one fresh set of limits across its separate charges", () => {
    const budget = createComputationScopedBudget(limits);
    const first = isolatedComputationBudget(budget), second = isolatedComputationBudget(budget);
    first.charge("maxCellReads", 6);
    budget.charge("maxCellReads", 1_000_000); // work outside any computation stays unmetered
    second.charge("maxCellReads", 10);
    expect(first.remaining("maxCellReads")).toBe(4);
    expect(second.remaining("maxCellReads")).toBe(0);
    expect(() => first.charge("maxCellReads", 5)).toThrow(new CalculationLimitError("maxCellReads"));
    expect(budget.remaining("maxCellReads")).toBe(Number.MAX_SAFE_INTEGER);
  });

  it("is the budget itself when it is an edit budget", () => {
    const budget = createCalculationBudget(limits);
    expect(isolatedComputationBudget(budget)).toBe(budget);
  });
});
