import {requireFiniteRuleEnumeration} from "./rule-enumeration-limit";
import {translateFormulaReferences, type FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import {getNamedRangeScope} from "@msheet/core/named-ranges";
import type {AuthoredSheet, AuthoredName} from "../model/workbook";
import type {Immutable} from "../internal/owned-data";
import type {CellShift} from "../internal/cell-shift";
import type {CalculationBudget} from "../model/calculation-limits";
import {collectRuleFormulas} from "./document-rule-formula-slots";
import {readStructuralFormulaBinding} from "./structural-formula-bindings";
import {validateCellShiftFormulaReferences} from "./cell-shift-formula-references";
import {constantFormulaText} from "./constant-formula-text";

/** Projection may represent lost references. Insertion commands must first
 * preserve actual rule instances and the authored base of each defined name. */
export function preflightCellShiftFormulaOwners(
  sheets: Readonly<Record<string, Immutable<Pick<AuthoredSheet, "id" | "name" | "conditionalFormats" | "dataValidationRules">>>>,
  names: Readonly<Record<string, Immutable<AuthoredName>>>, targetId: string,
  shift: CellShift, registry: FormulaFunctionRegistryReadView, budget: CalculationBudget) {
  if (shift.kind !== "insert") return;
  const target = sheets[targetId];
  for (const host of Object.values(sheets)) {
    budget.charge("maxCellReads", 1);
    for (const family of ["conditionalFormat", "validation"] as const) {
      const rules = family === "conditionalFormat" ? host.conditionalFormats : host.dataValidationRules;
      for (const rule of rules ?? []) {
        budget.charge("maxCellReads", 1);
        if ("scope" in rule && rule.scope) continue;
        const formulas = "type" in rule.condition
          ? collectRuleFormulas({family: "conditionalFormat", value: rule.condition}, budget)
          : collectRuleFormulas({family: "validation", value: rule.condition}, budget);
        const anchor = "formulaAnchor" in rule && rule.formulaAnchor ? rule.formulaAnchor
          : "formulaAnchor" in rule.condition && rule.condition.formulaAnchor ? rule.condition.formulaAnchor : rule.ranges[0].start;
        for (const formula of formulas) {
          budget.charge("maxCellReads", rule.formulaBindings?.length ?? 0);
          const slot = rule.formulaBindings?.find(slot => slot.formula === formula);
          if (rule.formulaBindings && !slot) throw new TypeError("Missing cell shift rule formula slot.");
          if (!slot) budget.charge("maxMaterializedCells", rule.ranges.length);
          const bindings = slot?.bindings ?? rule.ranges.map(range => ({range, basis: {formula, anchor, host, target}, transforms: []}));
          for (const binding of bindings) {
            const constant = constantFormulaText(binding.basis.formula, budget);
            if (!constant) requireFiniteRuleEnumeration(binding.range);
            const end = constant ? binding.range.start : binding.range.end;
            for (let row = binding.range.start.row; row <= end.row; row++)
            for (let col = binding.range.start.col; col <= end.col; col++) {
              budget.charge("maxCellReads", 1);
              const point = {row, col};
              if (host.id === targetId && !shift.mapCoordinate(point)) continue;
              if (!slot) budget.charge("maxExpressionSteps", formula.length);
              const text = slot ? readStructuralFormulaBinding(binding, point, budget, registry)
                : translateFormulaReferences(formula, row - anchor.row, col - anchor.col);
              validateCellShiftFormulaReferences(text, host.name, target.name, shift, budget);
            }
          }
        }
      }
    }
  }
  for (const name of Object.values(names)) {
    budget.charge("maxCellReads", 1);
    if (!name.refersTo || name.referenceError || name.source) continue;
    const point = name.baseCell ?? name.start, scope = getNamedRangeScope(name);
    const host = sheets[scope.kind === "worksheet" ? scope.sheetId : name.sheetId];
    let formula = name.refersTo;
    if (name.formulaBindings) {
      budget.charge("maxCellReads", name.formulaBindings.length);
      const owner = name.formulaBindings.find(owner => owner.callerSheetId === name.sheetId);
      if (!owner) throw new TypeError("Missing formula-name author binding.");
      budget.charge("maxCellReads", owner.bindings.length);
      const binding = owner.bindings.find(binding => point.row >= binding.range.start.row && point.row <= binding.range.end.row
        && point.col >= binding.range.start.col && point.col <= binding.range.end.col);
      if (!binding) throw new TypeError("Missing formula-name base binding.");
      formula = readStructuralFormulaBinding(binding, point, budget, registry);
    }
    validateCellShiftFormulaReferences(formula, host.name, target.name, shift, budget);
  }
}
