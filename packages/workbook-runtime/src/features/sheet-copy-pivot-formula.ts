import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import type { PivotFormulaProgram } from "../model/pivot-formula-program";
import { validateSheetCopyBindingOwners, type SheetCopyBindingOwners } from "./sheet-copy-bindings";

/** Copy report movement and structural history without resolving a finite set of
 * offsets. The same copied program continues to cover future generated offsets. */
export function copySheetPivotFormulaProgram(program: Immutable<PivotFormulaProgram>, owners: SheetCopyBindingOwners,
  budget: CalculationBudget): Immutable<PivotFormulaProgram> {
  validateSheetCopyBindingOwners(owners, budget);
  budget.charge("maxMaterializedCells", program.transforms.length + owners.tables.length + 3);
  const id = (value: string) => value === owners.source.id ? owners.target.id : value;
  const host = (value: {readonly id: string; readonly name: string}) => ({...value, id: id(value.id)});
  const tables = <T extends {readonly sheetId: string}>(values: readonly T[]) => values.map(value => {
    budget.charge("maxMaterializedCells", 1);
    return {...value, sheetId: id(value.sheetId)};
  });
  const transforms = program.transforms.map(step => {
    budget.charge("maxExpressionSteps", 1);
    if (step.kind === "move") return {...step, nameScope: {...step.nameScope,
      sourceSheetId: id(step.nameScope.sourceSheetId), targetSheetId: id(step.nameScope.targetSheetId)}};
    if (step.kind === "moveReport") return {...step, host: host(step.host)};
    if (step.kind === "structural") return {...step, target: host(step.target),
      ...(step.generatedRegions ? {generatedRegions: step.generatedRegions.map(region => {
        budget.charge("maxMaterializedCells", 1);
        return {...region, id: Object.hasOwn(owners.pivotIds, region.id) ? owners.pivotIds[region.id] : region.id};
      })} : {})};
    if (step.kind === "renameSheet" || step.kind === "deleteSheet") return {...step, sheetId: id(step.sheetId)};
    if (step.kind === "renameTableColumns") return {...step, tables: tables(step.tables)};
    if (step.kind === "invalidateTableColumns") return {...step, tables: tables(step.tables),
      ...(step.implicitRanges ? {implicitRanges: tables(step.implicitRanges)} : {})};
    return step;
  });
  return ownData<PivotFormulaProgram>({basis: {...program.basis, host: host(program.basis.host)}, transforms: [...transforms,
    {kind: "renameSheet", sheetId: owners.target.id, oldName: owners.source.name, newName: owners.target.name},
    ...owners.tables.map(({from, to}) => ({kind: "renameTable" as const, oldName: from, newName: to}))]});
}
