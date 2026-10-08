import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import type { StructuralFormulaBinding } from "../model/rule-formula-binding";

type Sheet = {readonly id: string; readonly name: string};
export interface SheetCopyBindingOwners {
  readonly source: Sheet;
  readonly target: Sheet;
  /** Targets must be fresh workbook names, distinct from every source name. */
  readonly tables: readonly {readonly from: string; readonly to: string}[];
  readonly pivotIds: Readonly<Record<string, string>>;
}

/** Preserve historical names/coordinates while moving owner identities. Final
 * renames happen after replay, so earlier clipping and donor copies stay exact. */
export function copySheetFormulaBindings(bindings: readonly Immutable<StructuralFormulaBinding>[], owners: SheetCopyBindingOwners,
  budget: CalculationBudget): readonly Immutable<StructuralFormulaBinding>[] {
  validateSheetCopyBindingOwners(owners, budget);
  const id = (value: string) => value === owners.source.id ? owners.target.id : value;
  const sheet = (value: Sheet) => ({...value, id: id(value.id)});
  const result: StructuralFormulaBinding[] = [];
  for (const binding of bindings) {
    budget.charge("maxMaterializedCells", binding.transforms.length + owners.tables.length + 3);
    const transforms = binding.transforms.map(step => {
      budget.charge("maxExpressionSteps", 1);
      if (step.kind === "move") return {...step, nameScope: {...step.nameScope,
        sourceSheetId: id(step.nameScope.sourceSheetId), targetSheetId: id(step.nameScope.targetSheetId)}};
      if (step.kind === "rehost") return {...step, source: sheet(step.source), target: sheet(step.target)};
      if (step.kind === "structural") return {...step, target: sheet(step.target),
        ...(step.generatedRegions ? {generatedRegions: step.generatedRegions.map(region => {
          budget.charge("maxMaterializedCells", 1);
          return {...region, id: Object.hasOwn(owners.pivotIds, region.id) ? owners.pivotIds[region.id] : region.id};
        })} : {})};
      if (step.kind === "renameSheet" || step.kind === "deleteSheet") return {...step, sheetId: id(step.sheetId)};
      const remapTables = <T extends {readonly sheetId: string}>(tables: readonly T[]) => tables.map(table => {
        budget.charge("maxMaterializedCells", 1);
        return {...table, sheetId: id(table.sheetId)};
      });
      if (step.kind === "renameTableColumns") return {...step, tables: remapTables(step.tables)};
      if (step.kind === "invalidateTableColumns") return {...step, tables: remapTables(step.tables),
        ...(step.implicitRanges ? {implicitRanges: remapTables(step.implicitRanges)} : {})};
      return step;
    });
    result.push({range: binding.range, basis: {...binding.basis, host: sheet(binding.basis.host), target: sheet(binding.basis.target),
      ...(binding.basis.referenceHost ? {referenceHost: sheet(binding.basis.referenceHost)} : {})},
      transforms: [...transforms, {kind: "renameSheet", sheetId: owners.target.id, oldName: owners.source.name, newName: owners.target.name},
        ...owners.tables.map(({from, to}) => ({kind: "renameTable" as const, oldName: from, newName: to}))]});
  }
  return ownData(result);
}

export function validateSheetCopyBindingOwners(owners: SheetCopyBindingOwners, budget: CalculationBudget): void {
  if (!owners.source.id || !owners.target.id || owners.source.id === owners.target.id || !owners.source.name || !owners.target.name)
    throw new TypeError("Invalid copied formula host.");
  const sources = new Set<string>(), targets = new Set<string>();
  for (const {from, to} of owners.tables) {
    budget.charge("maxExpressionSteps", 1 + from.length + to.length);
    if (!from || !to || sources.has(from.toUpperCase()) || targets.has(to.toUpperCase())) throw new TypeError("Invalid copied table names.");
    sources.add(from.toUpperCase()); targets.add(to.toUpperCase());
  }
  for (const target of targets) if (sources.has(target)) throw new TypeError("Copied table names must be fresh.");
}
