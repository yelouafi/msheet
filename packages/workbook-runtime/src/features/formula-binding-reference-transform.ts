import type { RuleReferenceTransform, StructuralFormulaBinding } from "../model/rule-formula-binding";
import type { Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import { renameStructuralFormulaBindingName, renameStructuralFormulaBindingWorkbook, transformStructuralFormulaBindingTables, renameStructuralFormulaBindingTable,
  deleteStructuralFormulaBindingSheet, renameStructuralFormulaBindings } from "./structural-formula-bindings";

/** Shared lifecycle validation and program construction for formula owners. */
export function transformFormulaBindingReferences(bindings: readonly Immutable<StructuralFormulaBinding>[],
  transform: Immutable<RuleReferenceTransform>, budget: CalculationBudget) {
  return transform.kind === "renameName" ? renameStructuralFormulaBindingName(bindings, transform, budget)
    : transform.kind === "renameWorkbook" ? renameStructuralFormulaBindingWorkbook(bindings, transform.oldName, transform.newName, budget, transform.nameKeys)
    : transform.kind === "renameTableColumns" || transform.kind === "invalidateTableColumns" ? transformStructuralFormulaBindingTables(bindings, transform, budget)
    : transform.kind === "deleteSheet" ? deleteStructuralFormulaBindingSheet(bindings, transform.sheetId, transform.sheetName, budget, transform.tableNames)
    : transform.kind === "renameSheet" ? renameStructuralFormulaBindings(bindings, transform.sheetId, transform.oldName, transform.newName, budget)
    : renameStructuralFormulaBindingTable(bindings, transform.oldName, transform.newName, budget);
}
