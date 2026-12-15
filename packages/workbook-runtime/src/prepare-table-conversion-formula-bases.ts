import {validationFormulaBasis} from "./features/validation-formula-basis";
import {getStructuredReferenceOccurrences} from "@msheet/formula-language";
import {getNamedRangeScope} from "@msheet/core/named-ranges";
import {ownData, type Immutable} from "./internal/owned-data";
import type {AuthoredWorkbook} from "./model/workbook";
import type {CalculationBudget} from "./model/calculation-limits";
import {collectRuleFormulas} from "./features/document-rule-formula-slots";
import {createRuleFormulaSlots} from "./features/create-rule-formula-slots";

/** A single displayed formula can have distinct implicit table meanings across
 * its callers. Capture those contexts before changing its presentation label. */
export function prepareTableConversionFormulaBases(document: Immutable<AuthoredWorkbook>, tableName: string, budget: CalculationBudget) {
  const key = tableName.toUpperCase();
  const affected = (formula: string) => {
    budget.charge("maxExpressionSteps", formula.length);
    return getStructuredReferenceOccurrences(formula).some(occurrence => occurrence.mode === "implicit" || occurrence.reference.tableName?.toUpperCase() === key);
  };
  const sheets = Object.fromEntries(Object.entries(document.sheets).map(([id, sheet]) => {
    budget.charge("maxMaterializedCells", 1);
    const conditionalFormats = sheet.conditionalFormats?.map(rule => {
      budget.charge("maxMaterializedCells", 1);
      if (rule.formulaBindings || rule.pivotFormulas || rule.scope) return rule;
      const formulas = collectRuleFormulas({family: "conditionalFormat", value: rule.condition}, budget);
      if (!formulas.some(affected)) return rule;
      const anchor = rule.formulaAnchor ?? rule.ranges[0]?.start;
      if (!anchor) return rule;
      return {...rule, formulaBindings: createRuleFormulaSlots(formulas, rule.ranges, anchor, sheet, budget)};
    });
    const dataValidationRules = sheet.dataValidationRules?.map(rule => {
      budget.charge("maxMaterializedCells", 1);
      if (rule.formulaBindings) return rule;
      const formulas = collectRuleFormulas({family: "validation", value: rule.condition}, budget);
      if (!formulas.some(affected)) return rule;
      const anchor = validationFormulaBasis(rule.condition).anchor ?? rule.ranges[0]?.start;
      if (!anchor) return rule;
      return {...rule, formulaBindings: createRuleFormulaSlots(formulas, rule.ranges, anchor, sheet, budget)};
    });
    return [id, {...sheet, ...(conditionalFormats ? {conditionalFormats} : {}), ...(dataValidationRules ? {dataValidationRules} : {})}];
  }));
  const names = Object.fromEntries(Object.entries(document.namedRanges).map(([id, name]) => {
    budget.charge("maxMaterializedCells", 1);
    if (name.refersTo === undefined || name.referenceError || name.formulaBindings || !affected(name.refersTo)) return [id, name];
    const scope = getNamedRangeScope(name), local = scope.kind === "worksheet" ? document.sheets[scope.sheetId] : undefined;
    const formulaBindings = Object.values(document.sheets).map(caller => {
      budget.charge("maxMaterializedCells", 2);
      const host = {id: caller.id, name: caller.name}, referenceHost = local ? {id: local.id, name: local.name} : host;
      return {callerSheetId: caller.id, bindings: [{range: {start: {row: 0, col: 0}, end: {row: caller.gridRows - 1, col: caller.gridCols - 1}},
        basis: {formula: name.refersTo!, anchor: name.baseCell ?? name.start, host, referenceHost, target: referenceHost}, transforms: []}]};
    });
    return [id, {...name, formulaBindings}];
  }));
  return ownData({sheets, names});
}
