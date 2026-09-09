import {ownData, type Immutable} from "./internal/owned-data";
import type {WorkbookState} from "./model/workbook";
import type {CalculationBudget} from "./model/calculation-limits";

/** Inspector metadata from one version. Authored and retained definitions are
 * deliberately separate; no source records, report cells or refresh are read. */
export function readPivotEditor(state: Immutable<WorkbookState>, pivotId: string, budget: CalculationBudget) {
  budget.charge("maxCellReads", 1);
  if (!Object.hasOwn(state.document.pivotTables, pivotId)) return null;
  const report = state.document.pivotTables[pivotId], source = state.document.pivotSources[report.sourceId];
  const retained = state.calculation.pivots[pivotId];
  budget.charge("maxMaterializedCells", retained ? retained.fields.length + retained.sourceSnapshot.fields.length + retained.definition.measures.length + retained.definition.filters.length : 0);
  return ownData({report, source, retained: retained ? {
    definition: retained.definitionSnapshot, effectiveMeasures: retained.definition.measures, effectiveFilters: retained.definition.filters, fields: retained.fields, sourceFields: retained.sourceSnapshot.fields,
    sourceRevision: retained.sourceRevision, resultRevision: retained.resultRevision,
    locale: retained.locale, sourceChanged: source.revision !== retained.sourceRevision,
    range: retained.layout.width && retained.layout.height ? {start: report.anchor,
      end: {row: report.anchor.row + retained.layout.height - 1, col: report.anchor.col + retained.layout.width - 1}} : null,
  } : null});
}
export type WorkbookPivotEditorData = NonNullable<ReturnType<typeof readPivotEditor>>;
