import { expect, it } from "vitest";
import { preparePivotDependencyOrder } from "../features/pivot-dependencies";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const range = (row: number, bottom = row, sheet = "Sheet") => ({sheet, top: row, bottom, left: 0, right: 0});
const budget = () => createCalculationBudget(resolveCalculationLimits());

it("orders valid one-way dependencies through formulas and spilled source positions", () => {
  const result = preparePivotDependencyOrder({budget: budget(),
    pivots: [{id: "A", source: range(3), output: range(10)}, {id: "B", source: range(20), output: range(30, 35)}],
    formulas: [{id: "formula", output: range(1, 4), reads: [range(34, 34, "sHeEt")]}],
  });
  expect(result).toMatchObject({status: "prepared", order: ["B", "A"], dependencies: {A: ["B"], B: []}});
});

it("returns concrete direct and transitive cycles involving Pivot output", () => {
  const pivots = [{id: "A", source: range(1), output: range(10)}, {id: "B", source: range(10), output: range(20)}];
  expect(preparePivotDependencyOrder({budget: budget(), pivots, formulas: [{id: "f", output: range(1), reads: [range(20)]}]}))
    .toMatchObject({status: "rejected", cycle: ["A", "B", "A"]});
  expect(preparePivotDependencyOrder({budget: budget(), pivots: [{id: "A", source: range(12), output: range(10, 15)}], formulas: []}))
    .toMatchObject({status: "rejected", cycle: ["A", "A"]});
});

it("does not confuse formula-only cycles or other worksheets with Pivot cycles", () => {
  const result = preparePivotDependencyOrder({budget: budget(), pivots: [{id: "A", source: range(1), output: range(20, 30)}],
    formulas: [{id: "f", output: range(1), reads: [range(2)]}, {id: "g", output: range(2), reads: [range(1), range(25, 25, "Other")]}]});
  expect(result).toMatchObject({status: "prepared", order: ["A"], dependencies: {A: []}});
});

it("traverses long formula chains and wide ranges without enumerating empty cells", () => {
  const formulas = Array.from({length: 15000}, (_, i) => ({id: String(i), output: range(i), reads: [range(i + 1)]}));
  const result = preparePivotDependencyOrder({budget: budget(), formulas, pivots: [
    {id: "A", source: range(0), output: range(50000)},
    {id: "B", source: range(100000, Number.MAX_SAFE_INTEGER - 1), output: range(15000)},
  ]});
  expect(result).toMatchObject({status: "prepared", order: ["B", "A"]});
});

it("charges graph work against the command budget", () => {
  expect(() => preparePivotDependencyOrder({budget: createCalculationBudget(resolveCalculationLimits({maxDependencyEdges: 1})), formulas: [],
    pivots: [{id: "A", source: range(1), output: range(1)}]})).toThrow("maxDependencyEdges");
});

it("retains independent ready work when another component is cyclic", () => {
  expect(preparePivotDependencyOrder({budget: budget(), formulas: [], pivots: [
    {id: "cyclic", source: range(1, 2), output: range(1)},
    {id: "upstream", source: range(10), output: range(2)},
  ]})).toMatchObject({status: "rejected", cycle: ["cyclic", "cyclic"], readyOrder: ["upstream"]});
});
