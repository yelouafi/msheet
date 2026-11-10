import {type FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import {getNamedRangeScope} from "@msheet/core/named-ranges";
import type {AuthoredSheet, AuthoredName} from "../model/workbook";
import type {Immutable} from "../internal/owned-data";
import type {CellShift} from "../internal/cell-shift";
import type {CalculationBudget} from "../model/calculation-limits";
import {readStructuralFormulaBinding} from "./structural-formula-bindings";
import {validateCellShiftFormulaReferences} from "./cell-shift-formula-references";

/** Projection may represent lost references. Insertion commands must first
 * preserve the authored base of each defined name. Rule instances replay in
 * worksheet space and may acquire reference errors. */
export function preflightCellShiftFormulaOwners(
  sheets: Readonly<Record<string, Immutable<Pick<AuthoredSheet, "id" | "name" | "conditionalFormats" | "dataValidationRules">>>>,
  names: Readonly<Record<string, Immutable<AuthoredName>>>, targetId: string,
  shift: CellShift, registry: FormulaFunctionRegistryReadView, budget: CalculationBudget) {
  if (shift.kind !== "insert") return;
  const target = sheets[targetId];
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
