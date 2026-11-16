import {validationFormulaBasis} from "./validation-formula-basis";
import {rewriteConditionalFormatConditionFormulas} from "@msheet/core/conditional-format-formulas";
import type {CellCoord, ConditionalFormatCondition, DataValidationCondition} from "@msheet/core/types";
import {translateFormulaReferences} from "@msheet/formula-language";
import {detachData} from "../internal/detach-data";
import {ownData} from "../internal/owned-data";
import type {CalculationBudget} from "../model/calculation-limits";
import type {CapturedRangeCopySource} from "../range-copy-source";

/** A single formula can be reanchored without changing its reference meaning.
 * Historical programs may vary across coverage and cannot be flattened by
 * translating one expression. Keep that distinction explicit for consumers. */
export function reanchorExportedRangeRules(sheet: CapturedRangeCopySource["sheet"], budget: CalculationBudget) {
  const translate = (formula: string, from: Readonly<CellCoord>, to: Readonly<CellCoord>) => {
    budget.charge("maxExpressionSteps", formula.length);
    return translateFormulaReferences(formula, to.row - from.row, to.col - from.col);
  };
  const conditionalFormats = (sheet.conditionalFormats ?? []).map(rule => {
    budget.charge("maxMaterializedCells", 1);
    if (rule.formulaBindings?.length || rule.pivotFormulas) throw new TypeError("A retained formula program cannot be reanchored as one expression.");
    const {formulaBindings: _bindings, pivotFormulas: _pivot, formulaAnchor, ...fields} = rule;
    const anchor = rule.ranges[0].start;
    let hasFormula = false;
    const condition = rewriteConditionalFormatConditionFormulas(detachData<ConditionalFormatCondition>(rule.condition), formula => {
      hasFormula = true; return translate(formula, formulaAnchor ?? anchor, anchor);
    });
    return {...fields, condition, ...(hasFormula || formulaAnchor ? {formulaAnchor: anchor} : {})};
  });
  const dataValidationRules = (sheet.dataValidationRules ?? []).map(rule => {
    budget.charge("maxMaterializedCells", 1);
    if (rule.formulaBindings?.length) throw new TypeError("A retained formula program cannot be reanchored as one expression.");
    const {formulaBindings: _bindings, ...fields} = rule;
    let condition = detachData<DataValidationCondition>(rule.condition);
    const basis = validationFormulaBasis(condition);
    if (basis.anchored) {
      const anchor = rule.ranges[0].start, from = basis.anchor ?? anchor;
      condition = detachData<DataValidationCondition>(basis.rebuild(slot => translate(slot.formula, from, anchor), anchor));
    }
    return {...fields, condition};
  });
  return ownData({conditionalFormats, dataValidationRules});
}
