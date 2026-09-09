import type { GeneratedReferenceRegion } from "./model/generated-reference-region";
import type { FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import { prepareStructuralNameFormulas } from "./features/structural-name-formulas";
import { prepareStructuralConditionalFormats } from "./features/structural-conditional-formats";
import type { AuthoredCell, AuthoredSheet, AuthoredWorkbook } from "./model/workbook";
import type { CellChange } from "./internal/cell-store";
import { ownData, type Immutable } from "./internal/owned-data";
import type { CalculationBudget } from "./model/calculation-limits";
import { planStructuralSheetBase } from "./prepare-structural-sheet-base";
import { planStructuralHyperlinks } from "./features/structural-hyperlinks";
import { prepareStructuralValidationRules } from "./features/structural-validation-rules";
import { prepareStructuralNameTargets } from "./features/structural-name-targets";
import { prepareStructuralObjectAnchors } from "./features/structural-object-anchors";
import { prepareStructuralChartReferences } from "./features/structural-chart-references";
import { prepareChartNameSources } from "./features/chart-name-sources";
import { planStructuralCellFormulas } from "./features/structural-cell-formulas";
import { reconcileCellChanges } from "./internal/reconcile-cell-changes";

/** Private root stage. This is not a complete publication candidate: formula and
 * rule bases, tables/Pivots and calculation must still settle on its output. */
export function* planStructuralWorkbookBase(document: Immutable<AuthoredWorkbook>, sheetId: string,
  axis: "row" | "col", kind: "insert" | "delete", index: number, count: number, budget: CalculationBudget, generatedRegions?: readonly GeneratedReferenceRegion[],
  registry?: FormulaFunctionRegistryReadView) {
  if (!Object.hasOwn(document.sheets, sheetId)) throw new TypeError("Missing structural target worksheet.");
  const local = yield* planStructuralSheetBase(document.sheets[sheetId], axis, kind, index, count, budget, generatedRegions);
  const sheets: Record<string, Immutable<AuthoredSheet>> = Object.create(null);
  const changes: Record<string, readonly CellChange<AuthoredCell>[]> = Object.create(null);
  for (const id in document.sheets) {
    if (!Object.hasOwn(document.sheets, id)) continue;
    budget.charge("maxMaterializedCells", 1);
    const sheet = id === sheetId ? local.sheet : document.sheets[id];
    // The local stage already transformed links in relocated cells exactly once.
    const links = id === sheetId ? undefined : yield* planStructuralHyperlinks(sheet.cells, sheetId, axis, local.splice, budget, generatedRegions);
    const formulas = yield* planStructuralCellFormulas(links ? links.cells : sheet.cells, sheet.name, local.sheet.name, axis, local.splice, budget, generatedRegions);
    const final = reconcileCellChanges<AuthoredCell>(document.sheets[id].cells, formulas.cells,
      [id === sheetId ? local.changes : [], links?.changes ?? [], formulas.changes], budget);
    if (final.changes.length) changes[id] = final.changes;
    const rules = prepareStructuralValidationRules(sheet.dataValidationRules, {id: sheet.id, name: sheet.name},
      {id: local.sheet.id, name: local.sheet.name}, axis, local.splice, budget, generatedRegions, registry);
    const conditionalFormats = prepareStructuralConditionalFormats(sheet.conditionalFormats, {id: sheet.id, name: sheet.name},
      {id: local.sheet.id, name: local.sheet.name}, axis, local.splice, budget,
      generatedRegions === undefined ? undefined : {pivots: document.pivotTables, generatedRegions}, registry);
    sheets[id] = conditionalFormats === sheet.conditionalFormats && final.cells === sheet.cells && rules === sheet.dataValidationRules ? sheet
      : ownData({...sheet, cells: final.cells, ...(rules === undefined ? {} : {dataValidationRules: rules}),
        ...(conditionalFormats === undefined ? {} : {conditionalFormats})});
  }
  // Rewrite existing formula names before converting newly split rectangles;
  // otherwise the just-projected absolute union would receive the splice twice.
  const formulaNames = prepareStructuralNameFormulas(document.namedRanges, document.sheets, sheetId, axis, local.splice, budget, generatedRegions);
  const namedRanges = prepareStructuralNameTargets(formulaNames, sheetId, axis, local.splice, budget,
    generatedRegions === undefined ? undefined : {sheetName: local.sheet.name, regions: generatedRegions});
  const anchors = prepareStructuralObjectAnchors(document.sheetObjects, sheetId, axis, local.splice, budget);
  const references = prepareStructuralChartReferences(anchors.objects, sheetId, axis, local.splice, budget, generatedRegions);
  const sheetObjects = prepareChartNameSources(references, namedRanges, budget);
  return {document: ownData({...document, sheets, namedRanges, sheetObjects}), changes: ownData(changes),
    removedObjectIds: anchors.removedObjectIds, splice: local.splice};
}

export function prepareStructuralWorkbookBase(...args: Parameters<typeof planStructuralWorkbookBase>) {
  const plan = planStructuralWorkbookBase(...args);
  let step = plan.next();
  while (!step.done) step = plan.next();
  return step.value;
}
