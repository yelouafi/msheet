import {describe, expect, it} from "vitest";
import {FORMULA_FUNCTION_PACK as aggregates} from "@msheet/formula-pack-aggregates";
import {FORMULA_FUNCTION_PACK as logical} from "@msheet/formula-pack-logical";
import {FORMULA_FUNCTION_PACK as reference} from "@msheet/formula-pack-reference";
import {WorkbookRuntime} from "../WorkbookRuntime";
import {prepareCalculation} from "../features/calculation";
import {createFormulaEnvironment} from "../formula-environment";
import {readStoredCell} from "../internal/cell-store";
import {CalculationLimitError, createCalculationBudget, createCommandBudget, resolveCalculationLimits, type CalculationBudget, type ComputationScopedBudget} from "../model/calculation-limits";
import type {CalculatedCell} from "../model/workbook";

// R2: only a failure of a formula's own scope may become that formula's #CALC!. A failure of the command's budget
// is always a refusal, even when a tolerable limit of the same formula or an earlier one is already pending.

const packs = [aggregates, logical, reference];
const limits = resolveCalculationLimits({maxCellReads: 5});

/** A command budget that also fails, with command origin, any charge of two or more materialized cells made while
 * `armed` (the three-cell array constants below; the per-pass table charge is zero). It stands for any
 * command-level charge that reaches calculation while a formula evaluates. */
function failingCommandBudget(): {budget: ComputationScopedBudget; arm(): void} {
  const real = createCommandBudget(limits);
  let armed = false;
  const budget: ComputationScopedBudget = {
    ...real,
    charge(limit: Parameters<CalculationBudget["charge"]>[0], amount: number) {
      if (armed && limit === "maxMaterializedCells" && amount >= 2) throw new CalculationLimitError(limit, "command");
      real.charge(limit, amount);
    },
  };
  return {budget, arm: () => { armed = true; }};
}

async function stateWith(formulas: (string | {row: number; col: number; input: string})[]) {
  const runtime = new WorkbookRuntime({formulaFunctionPacks: packs}, () => {});
  // D1:E50 hold values: a read of blank cells past the used rows of a tall range costs nothing.
  const data = Array.from({length: 50}, (_, row) => [3, 4].map(col => ({row, col, input: "1"}))).flat();
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [...data, ...formulas.map((formula, row) => typeof formula === "string" ? {row, col: 0, input: formula} : formula)]});
  return runtime.read().state;
}
function calculate(state: Awaited<ReturnType<typeof stateWith>>, budget: ComputationScopedBudget) {
  return prepareCalculation({
    sheets: state.document.sheets, names: state.document.namedRanges, previousVolatileFormulas: state.calculation.volatileFormulas,
    previousSpillAnchors: state.calculation.spillAnchors, previousReadIndex: state.calculation.readIndex,
    previousCells: state.calculation.cells, previousPrograms: state.calculation.programs,
    previousDependencies: state.calculation.dependencies, changes: {}, settings: state.document.settings,
    registry: createFormulaEnvironment(packs), now: new Date(0), limits, budget, full: true,
  });
}

describe("the origin of a calculation limit failure", () => {
  it("lets a formula's own limit become its #CALC! (control)", async () => {
    const state = await stateWith(["=SUM(D1:D20)"]);
    const {budget} = failingCommandBudget();
    const cells = calculate(state, budget).cells["sheet-1"];
    const cell = readStoredCell<CalculatedCell>(cells, 0, 0);
    expect(cell.present && cell.value.value).toMatchObject({kind: "error", type: "#CALC!"});
  });

  it("refuses a command-origin failure that comes after an earlier formula's tolerated limit", async () => {
    const state = await stateWith(["=SUM(D1:D20)", "=SUM({1,2,3})"]);
    const {budget, arm} = failingCommandBudget();
    arm();
    expect(() => calculate(state, budget)).toThrow(new CalculationLimitError("maxMaterializedCells", "command"));
  });

  it("refuses a command-origin failure of a formula evaluated while another formula's tolerable limit is pending", async () => {
    // A1's own limit is exceeded and swallowed by IFERROR; its fallback then evaluates B1 (a dynamic reference).
    const state = await stateWith([{row: 0, col: 0, input: '=IFERROR(SUM(E1:E50),INDIRECT("B1"))'}, {row: 0, col: 1, input: "=SUM({1,2,3})"}]);
    const control = calculate(state, failingCommandBudget().budget).cells["sheet-1"];
    expect([readStoredCell<CalculatedCell>(control, 0, 0), readStoredCell<CalculatedCell>(control, 0, 1)].map(cell => cell.present && cell.value.value))
      .toEqual([{kind: "error", type: "#CALC!"}, {kind: "number", value: 6}]);
    const {budget, arm} = failingCommandBudget();
    arm();
    expect(() => calculate(state, budget)).toThrow(new CalculationLimitError("maxMaterializedCells", "command"));
  });

  it("fails loudly when calculation is given a budget that is not scoped, instead of metering formulas cumulatively", async () => {
    const state = await stateWith(["=SUM(D1:D20)"]);
    expect(() => calculate(state, createCalculationBudget(limits) as ComputationScopedBudget)).toThrow(TypeError);
  });

  it("rejects a command-origin failure (maxDynamicDepth through a name) that follows the same formula's swallowed own limit, keeping the version", async () => {
    const calculationLimits = {maxCellReads: 5, maxDynamicDepth: 1};
    const runtime = new WorkbookRuntime({formulaFunctionPacks: packs, calculationLimits}, () => {});
    expect((await runtime.execute({kind: "name.setFormula", name: "N", sheetId: "sheet-1", baseCell: {row: 0, col: 0}, refersTo: "=1"})).status).toBe("committed");
    const before = runtime.read();
    const result = await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=IFERROR(SUM(D1:D20),N)"}]});
    expect(result).toMatchObject({status: "rejected", code: "calculationLimit", message: "Calculation limit exceeded: maxDynamicDepth"});
    expect(runtime.read()).toBe(before);
  });
});
