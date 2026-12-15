import type { CellCoord } from "@msheet/core/types";
import { translateFormulaReferences, type FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import type { Immutable } from "../internal/owned-data";
import type { CalculationBudget, CumulativeCalculationLimit } from "../model/calculation-limits";
import type { AuthoredName } from "../model/workbook";
import { createRuleFormulaBindingReader } from "./rule-formula-binding-reader";

/** Formula resolution shared by ordering and evaluation. Only immutable name
 * data and caller coordinates enter; no workbook mutation authority is retained. */
export function createNameFormulaReader(budget: CalculationBudget, registry: FormulaFunctionRegistryReadView) {
  // Building a binding reader is charged on every use of the name, not only the first: what a formula costs must
  // not depend on which formula resolved the name before it. The construction charges are recorded and replayed.
  const readers = new Map<object, {reader: ReturnType<typeof createRuleFormulaBindingReader>; charges: [CumulativeCalculationLimit, number][]}>();
  return Object.freeze({
    resolve(defined: Immutable<AuthoredName>, caller: {readonly sheetId: string; readonly cell: Immutable<CellCoord>}) {
      if (defined.refersTo === undefined) return undefined;
      let formula: string;
      if (defined.formulaBindings) {
        let built = readers.get(defined);
        if (built) for (const [limit, amount] of built.charges) budget.charge(limit, amount);
        else {
          const charges: [CumulativeCalculationLimit, number][] = [];
          let building = true;
          const recording: CalculationBudget = {remaining: limit => budget.remaining(limit), charge(limit, amount) {
            budget.charge(limit, amount);
            if (!building) return;
            const entry = charges.find(candidate => candidate[0] === limit);
            if (entry) entry[1] += amount; else charges.push([limit, amount]);
          }};
          recording.charge("maxMaterializedCells", defined.formulaBindings.length);
          built = {reader: createRuleFormulaBindingReader(defined.formulaBindings.map(owner => ({
            sheetId: owner.callerSheetId, ruleId: defined.name,
            formula: defined.refersTo!, bindings: owner.bindings,
          })), recording, registry), charges};
          building = false;
          readers.set(defined, built);
        }
        const reader = built.reader;
        const resolved = reader.resolve({sheetId: caller.sheetId, ruleId: defined.name,
          formula: defined.refersTo, cell: caller.cell});
        if (resolved === undefined) throw new TypeError("Missing named-formula caller binding.");
        formula = resolved;
      } else {
        const base = defined.baseCell ?? defined.start;
        budget.charge("maxExpressionSteps", defined.refersTo.length);
        formula = translateFormulaReferences(defined.refersTo, caller.cell.row - base.row, caller.cell.col - base.col);
      }
      budget.charge("maxExpressionSteps", formula.length);
      return formula;
    },
  });
}
export type NameFormulaReader = ReturnType<typeof createNameFormulaReader>;
