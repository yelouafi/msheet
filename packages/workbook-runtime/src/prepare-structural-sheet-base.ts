import type { GeneratedReferenceRegion } from "./model/generated-reference-region";
import type { AuthoredCell, AuthoredSheet } from "./model/workbook";
import { ownData, type Immutable } from "./internal/owned-data";
import { AxisSplice } from "./internal/axis-splice";
import { reconcileCellChanges } from "./internal/reconcile-cell-changes";
import type { CalculationBudget } from "./model/calculation-limits";
import { planStructuralCellPositions } from "./features/structural-cell-positions";
import { planStructuralHyperlinks } from "./features/structural-hyperlinks";
import { prepareStructuralAxisMetadata } from "./features/structural-axis-metadata";
import { prepareStructuralOutlines } from "./features/structural-outlines";
import { prepareStructuralMerges } from "./features/structural-merges";
import { prepareStructuralPrintSettings } from "./features/structural-print-settings";
import { prepareStructuralProtection } from "./features/structural-protection";
import { prepareStructuralBorders } from "./features/structural-borders";
import { prepareStructuralFilters } from "./features/structural-filters";

/** Private root participant, not a complete command candidate. Workbook formula,
 * rule, table, Pivot and object owners must still settle before publishing. */
export function* planStructuralSheetBase(sheet: Immutable<AuthoredSheet>, axis: "row" | "col",
  kind: "insert" | "delete", index: number, count: number, budget: CalculationBudget, generatedRegions?: readonly GeneratedReferenceRegion[]) {
  if (axis !== "row" && axis !== "col") throw new TypeError("Invalid worksheet axis.");
  const splice = new AxisSplice(kind, axis === "row" ? sheet.gridRows : sheet.gridCols, index, count);
  const moved = yield* planStructuralCellPositions(sheet.cells, axis, splice, budget);
  const linked = yield* planStructuralHyperlinks(moved.cells, sheet.id, axis, splice, budget, generatedRegions);
  const metadata = prepareStructuralAxisMetadata(axis === "row"
    ? {sizes: sheet.rowHeights, hidden: sheet.hiddenRows, frozen: sheet.frozenRows}
    : {sizes: sheet.columnWidths, hidden: sheet.hiddenColumns, frozen: sheet.frozenColumns}, splice, budget);
  const groupKey = axis === "row" ? "rowGroups" : "columnGroups";
  const groups = sheet[groupKey];
  const next = {...sheet, cells: linked.cells,
    borderEdges: prepareStructuralBorders(sheet.borderEdges, axis, splice, budget),
    ...(sheet.filters === undefined ? {} : {filters: prepareStructuralFilters(sheet.filters, axis, splice, budget)}),
    merges: prepareStructuralMerges(sheet.merges, axis, splice, budget),
    ...(axis === "row" ? {gridRows: splice.nextSize, rowHeights: metadata.sizes,
      ...(metadata.hidden === undefined ? {} : {hiddenRows: metadata.hidden}), ...(metadata.frozen === undefined ? {} : {frozenRows: metadata.frozen})}
      : {gridCols: splice.nextSize, columnWidths: metadata.sizes,
        ...(metadata.hidden === undefined ? {} : {hiddenColumns: metadata.hidden}), ...(metadata.frozen === undefined ? {} : {frozenColumns: metadata.frozen})}),
    ...(groups === undefined ? {} : {[groupKey]: prepareStructuralOutlines(groups, splice, budget)}),
    ...(sheet.printSettings === undefined ? {} : {printSettings: prepareStructuralPrintSettings(sheet.printSettings, axis, splice, budget)}),
    ...(sheet.protection === undefined ? {} : {protection: prepareStructuralProtection(sheet.protection, axis, splice, budget)}),
  };
  // Publishable effects must describe original-to-final cells, not intermediate
  // movement followed by separate target rewrites at the same coordinates.
  const final = reconcileCellChanges<AuthoredCell>(sheet.cells, linked.cells, [moved.changes, linked.changes], budget);
  return {sheet: ownData({...next, cells: final.cells}), changes: final.changes, splice};
}

export function prepareStructuralSheetBase(...args: Parameters<typeof planStructuralSheetBase>) {
  const plan = planStructuralSheetBase(...args);
  let step = plan.next();
  while (!step.done) step = plan.next();
  return step.value;
}
