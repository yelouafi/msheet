import {clearManualRowsInBody} from "./features/filter-snapshot-rows";
import {MAX_ROWS, MAX_COLS} from "@msheet/core/cell-address";
import {buildRowFormatRuns, buildColumnFormatRuns} from "@msheet/core/axis-formats";
import type {AxisFormatRun} from "@msheet/core/types";
import type { GeneratedReferenceRegion } from "./model/generated-reference-region";
import type { AuthoredCell, AuthoredSheet } from "./model/workbook";
import { ownData, type Immutable } from "./internal/owned-data";
import { AxisSplice } from "./internal/axis-splice";
import { reconcileCellChanges } from "./internal/reconcile-cell-changes";
import type { CalculationBudget } from "./model/calculation-limits";
import { planStructuralCellPositions } from "./features/structural-cell-positions";
import { planStructuralInsertedFormats } from "./features/structural-inserted-formats";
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
  const inherited = kind === "insert" && index > 0
    ? yield* planStructuralInsertedFormats(sheet.cells, moved.cells, axis, splice,
      axis === "row" ? sheet.gridCols : sheet.gridRows, budget)
    : {cells: moved.cells, changes: []};
  const linked = yield* planStructuralHyperlinks(inherited.cells, sheet.id, axis, splice, budget, generatedRegions);
  const droppedBodies: {top: number; bottom: number}[] = [];
  const filters = prepareStructuralFilters(sheet.filters, axis, splice, budget, droppedBodies);
  let cleared = sheet;
  for (const body of droppedBodies) cleared = clearManualRowsInBody(cleared, body, budget);
  const metadata = prepareStructuralAxisMetadata(axis === "row"
    ? {sizes: sheet.rowHeights, hidden: cleared.hiddenRows, frozen: sheet.frozenRows}
    : {sizes: sheet.columnWidths, hidden: sheet.hiddenColumns, frozen: sheet.frozenColumns}, splice, budget);
  const groupKey = axis === "row" ? "rowGroups" : "columnGroups";
  const groups = sheet[groupKey];
  const formatKey = axis === "row" ? "rowFormats" : "columnFormats";
  const {[formatKey]: formats, ...base} = sheet;
  const projectedFormats = formats === undefined ? undefined : projectStructuralAxisFormats(formats, kind, index, count,
    axis === "row" ? MAX_ROWS : MAX_COLS, budget, axis);
  const next = {...base, ...(cleared.hiddenRows === undefined ? {} : {hiddenRows: cleared.hiddenRows}), cells: linked.cells,
    ...(projectedFormats === undefined ? {} : {[formatKey]: projectedFormats}),
    borderEdges: prepareStructuralBorders(sheet.borderEdges, axis, splice, budget),
    ...(sheet.filters === undefined ? {} : {filters}),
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
  const final = reconcileCellChanges<AuthoredCell>(sheet.cells, linked.cells, [moved.changes, inherited.changes, linked.changes], budget);
  return {sheet: ownData({...next, cells: final.cells}), changes: final.changes, splice};
}

export function prepareStructuralSheetBase(...args: Parameters<typeof planStructuralSheetBase>) {
  const plan = planStructuralSheetBase(...args);
  let step = plan.next();
  while (!step.done) step = plan.next();
  return step.value;
}

/** Axis inheritance is worksheet-space coverage, separate from sparse cell
 * movement. Insertion copies p-1; deletion retains and joins surviving pieces. */
function projectStructuralAxisFormats(runs: readonly Immutable<AxisFormatRun>[], kind: "insert" | "delete",
  index: number, count: number, limit: number, budget: CalculationBudget, axis: "row" | "col") {
  const segments: Immutable<AxisFormatRun>[] = [];
  const append = (start: number, end: number, format: Immutable<AxisFormatRun>["format"]) => {
    end = Math.min(end, limit - 1);
    if (start > end) return;
    budget.charge("maxMaterializedCells", 1);
    segments.push({start, end, format});
  };
  for (const run of runs) {
    budget.charge("maxExpressionSteps", 1);
    if (kind === "insert") {
      // A run ending at p-1 also grows into the inserted interval.
      if (run.end < index - 1) append(run.start, run.end, run.format);
      else if (run.start >= index) append(run.start + count, run.end + count, run.format);
      else append(run.start, run.end + count, run.format);
    } else {
      append(run.start, Math.min(run.end, index - 1), run.format);
      append(Math.max(run.start, index + count) - count, run.end - count, run.format);
    }
  }
  return ownData((axis === "row" ? buildRowFormatRuns : buildColumnFormatRuns)(segments));
}
