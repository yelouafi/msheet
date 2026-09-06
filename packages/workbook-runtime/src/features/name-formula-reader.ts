import type { CellCoord } from "@msheet/core/types";
import { translateFormulaReferences, type FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import type { Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import type { AuthoredName } from "../model/workbook";
import { createRuleFormulaBindingReader } from "./rule-formula-binding-reader";

/** Formula resolution shared by ordering and evaluation. Only immutable name
 * data and caller coordinates enter; no workbook mutation authority is retained. */
export function createNameFormulaReader(budget: CalculationBudget, registry: FormulaFunctionRegistryReadView) {
  const readers = new Map<object, ReturnType<typeof createRuleFormulaBindingReader>>();
  return Object.freeze({
    resolve(defined: Immutable<AuthoredName>, caller: {readonly sheetId: string; readonly cell: Immutable<CellCoord>}) {
      if (defined.refersTo === undefined) return undefined;
      let formula: string;
      if (defined.formulaBindings) {
        let reader = readers.get(defined);
        if (!reader) {
          budget.charge("maxMaterializedCells", defined.formulaBindings.length);
          reader = createRuleFormulaBindingReader(defined.formulaBindings.map(owner => ({
            sheetId: owner.callerSheetId, ruleId: defined.name,
            formula: defined.refersTo!, bindings: owner.bindings,
          })), budget, registry);
          readers.set(defined, reader);
        }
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
