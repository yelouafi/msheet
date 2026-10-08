import { copySheetChart } from "./features/sheet-copy-chart";
import { copySheetSlicer } from "./features/sheet-copy-slicer";
import { ownData, type Immutable } from "./internal/owned-data";
import type { CalculationBudget } from "./model/calculation-limits";
import type { SheetObject } from "./model/chart";
import type { WorkbookState } from "./model/workbook";
import type { prepareWorkbookSheetCopyOwners } from "./prepare-sheet-copy-owners";
import type { prepareWorkbookSheetCopyPivots } from "./prepare-sheet-copy-pivots";

/** Clone complete object payloads with reserved identities. Slicer filter
 * reconciliation remains part of whole-candidate preparation. */
export function prepareWorkbookSheetCopyObjects(state: Immutable<WorkbookState>, plan: ReturnType<typeof prepareWorkbookSheetCopyOwners>,
  pivots: Pick<ReturnType<typeof prepareWorkbookSheetCopyPivots>, "sourceFields" | "reportFields">, budget: CalculationBudget) {
  const objects: Record<string, Immutable<SheetObject>> = Object.create(null);
  for (const [previousId, id] of Object.entries(plan.mapping.objects)) {
    budget.charge("maxExpressionSteps", 1);
    const source = state.document.sheetObjects[previousId], name = plan.names.objects[previousId];
    if (!source || !name) throw new TypeError("Missing copied sheet object owner.");
    const external = source.sheetId !== plan.bindings.source.id;
    if (external && (source.kind !== "slicer" || !Object.hasOwn(plan.mapping.pivotSources, source.slicer.sourceId)))
      throw new TypeError("Invalid external copied sheet object owner.");
    budget.charge("maxMaterializedCells", 1);
    const targetSheet = state.document.sheets[plan.bindings.source.id]!;
    // Dependency controls join the copied sheet. Retain their floating size and
    // offsets, constraining the anchor cell when the source grid was larger.
    const header = {id, name, sheetId: plan.bindings.target.id,
      ...(external ? {anchor: {...source.anchor, cell: {
        row: Math.min(source.anchor.cell.row, targetSheet.gridRows - 1),
        col: Math.min(source.anchor.cell.col, targetSheet.gridCols - 1),
      }}} : {})};
    objects[id] = source.kind === "chart" ? ownData({...source, ...header,
      ...(source.chart ? {chart: copySheetChart(source.chart, {...plan.mapping, reportFields: pivots.reportFields}, budget)} : {})})
      : source.kind === "slicer" ? ownData({...source, ...header,
        slicer: copySheetSlicer(source.slicer, {...plan.mapping, sourceFields: pivots.sourceFields}, budget)})
        : ownData({...source, ...header});
  }
  return ownData(objects);
}
