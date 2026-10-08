import {ownData} from "../internal/owned-data";
import {decodeTableRangeConversion} from "./table-range-conversion-binding";
import type { RuleReferenceTransform, StructuralFormulaBinding } from "../model/rule-formula-binding";
import type { Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import { renameStructuralFormulaBindingName, renameStructuralFormulaBindingWorkbook, transformStructuralFormulaBindingTables, renameStructuralFormulaBindingTable,
  deleteStructuralFormulaBindingSheet, renameStructuralFormulaBindings } from "./structural-formula-bindings";

/** Shared lifecycle validation and program construction for formula owners. */
export function transformFormulaBindingReferences(bindings: readonly Immutable<StructuralFormulaBinding>[],
  transform: Immutable<RuleReferenceTransform>, budget: CalculationBudget) {
  if (transform.kind === "convertTableToRange") {
    const converted = decodeTableRangeConversion(transform, budget);
    return ownData(bindings.map(binding => {
      budget.charge("maxMaterializedCells", binding.transforms.length + 2);
      return {...binding, transforms: [...binding.transforms, converted]};
    }));
  }
  return transform.kind === "renameName" ? renameStructuralFormulaBindingName(bindings, transform, budget)
    : transform.kind === "renameWorkbook" ? renameStructuralFormulaBindingWorkbook(bindings, transform.oldName, transform.newName, budget, transform.nameKeys)
    : transform.kind === "renameTableColumns" || transform.kind === "invalidateTableColumns" ? transformStructuralFormulaBindingTables(bindings, transform, budget)
    : transform.kind === "deleteSheet" ? deleteStructuralFormulaBindingSheet(bindings, transform.sheetId, transform.sheetName, budget, transform.tableNames)
    : transform.kind === "renameSheet" ? renameStructuralFormulaBindings(bindings, transform.sheetId, transform.oldName, transform.newName, budget)
    : renameStructuralFormulaBindingTable(bindings, transform.oldName, transform.newName, budget);
}
