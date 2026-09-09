import { copySheetPivotDefinition } from "./features/sheet-copy-pivot-definition";
import { copySheetPivotSource } from "./features/sheet-copy-pivot-source";
import { copySheetPivotCapture } from "./features/sheet-copy-pivot-capture";
import { runPivotCalculationPlan, type PivotCalculationPlan } from "./internal/pivot-calculation-plan";
import { ownData, type Immutable } from "./internal/owned-data";
import type { CalculationBudget } from "./model/calculation-limits";
import type { AuthoredPivot, CalculatedPivot, PivotSource, WorkbookState } from "./model/workbook";
import type { prepareWorkbookSheetCopyOwners } from "./prepare-sheet-copy-owners";

type CopiedPivots = Immutable<{
  sources: Record<string, PivotSource>; reports: Record<string, AuthoredPivot>;
  sourceFields: Record<string, Record<string, string>>; reportFields: Record<string, Record<string, string>>;
  calculations: Record<string, CalculatedPivot>;
}>;

/** Copy authored Pivot owners and reconstruct results from their exact retained
 * inputs. No live cell read or refresh participates in sheet duplication. */
export function prepareWorkbookSheetCopyPivots(...args: Parameters<typeof planWorkbookSheetCopyPivots>): CopiedPivots {
  return runPivotCalculationPlan(planWorkbookSheetCopyPivots(...args));
}

export function* planWorkbookSheetCopyPivots(state: Immutable<WorkbookState>, plan: ReturnType<typeof prepareWorkbookSheetCopyOwners>, budget: CalculationBudget): PivotCalculationPlan<CopiedPivots> {
  const sources: Record<string, Immutable<PivotSource>> = Object.create(null);
  const sourceFields: Record<string, Record<string, string>> = Object.create(null);
  const reports: Record<string, Immutable<AuthoredPivot>> = Object.create(null);
  const reportFields: Record<string, Readonly<Record<string, string>>> = Object.create(null);
  const calculations: Record<string, Immutable<CalculatedPivot>> = Object.create(null);
  const addField = (sourceId: string, fieldId: string, kind: "columns" | "pivotFields") => {
    budget.charge("maxExpressionSteps", 1 + fieldId.length);
    const fields = sourceFields[sourceId]!;
    if (Object.hasOwn(fields, fieldId)) return;
    const target = Object.hasOwn(plan.mapping[kind], fieldId) ? plan.mapping[kind][fieldId] : undefined;
    if (!target) throw new TypeError("Missing copied source field identity.");
    budget.charge("maxMaterializedCells", 1);
    fields[fieldId] = target;
  };
  for (const sourceId of Object.keys(plan.mapping.pivotSources)) {
    const source = state.document.pivotSources[sourceId];
    if (!source) throw new TypeError("Missing copied authored Pivot source.");
    budget.charge("maxMaterializedCells", 2);
    sourceFields[sourceId] = Object.create(null);
    sources[plan.mapping.pivotSources[sourceId]!] = copySheetPivotSource(source, plan.mapping, budget);
    if (source.kind === "table") {
      const table = state.document.tables[source.tableId];
      if (!table) throw new TypeError("Missing copied Pivot source table.");
      for (const column of table.columns) addField(sourceId, column.id, "columns");
    } else if (source.kind === "range") for (const id of source.fieldIds) addField(sourceId, id, "pivotFields");
    else for (const field of source.fields) addField(sourceId, field.id, "pivotFields");
  }
  // Captures can retain removed fields or an earlier table/region source shape.
  // Current owners establish the mapping first; history extends it only for
  // retired fields, preserving one identity across the source's revisions.
  for (const result of Object.values(state.calculation.pivots)) {
    budget.charge("maxExpressionSteps", 1);
    const capture = result.sourceSnapshot;
    if (!Object.hasOwn(sourceFields, capture.source.id)) continue;
    for (const field of capture.fields) addField(capture.source.id, field.id, capture.source.kind === "table" ? "columns" : "pivotFields");
  }
  for (const [previousId, id] of Object.entries(plan.mapping.pivots)) {
    const report = state.document.pivotTables[previousId], name = plan.names.pivots[previousId];
    if (!report || report.sheetId !== plan.bindings.source.id || !name) throw new TypeError("Missing copied Pivot report owner.");
    budget.charge("maxMaterializedCells", 2);
    const copied = copySheetPivotDefinition(report.definition, id, sourceFields[report.sourceId] ?? {}, plan.mapping.objects, budget);
    reports[id] = ownData({...report, id, name, sheetId: plan.bindings.target.id,
      sourceId: Object.hasOwn(plan.mapping.pivotSources, report.sourceId) ? plan.mapping.pivotSources[report.sourceId]! : report.sourceId,
      definition: copied.definition});
    reportFields[id] = copied.fields;
    const retained = state.calculation.pivots[previousId];
    if (!retained) throw new TypeError("Missing retained copied Pivot result.");
    const capture = retained.sourceSnapshot;
    const copiedCapture = Object.hasOwn(sourceFields, capture.source.id)
      ? copySheetPivotCapture(capture, {sourceId: plan.mapping.pivotSources[capture.source.id]!,
        sheetId: Object.hasOwn(plan.mapping.sheets, capture.sheetId) ? plan.mapping.sheets[capture.sheetId]! : capture.sheetId,
        fields: sourceFields[capture.source.id]!, tables: plan.mapping.tables}, budget)
      : capture;
    const retainedDefinition = copySheetPivotDefinition(retained.definitionSnapshot, id,
      sourceFields[capture.source.id] ?? {}, plan.mapping.objects, budget).definition;
    const reconstructed = yield {source: copiedCapture, definition: retainedDefinition, locale: retained.locale, budget};
    calculations[id] = ownData({...reconstructed, sourceRevision: retained.sourceRevision, resultRevision: retained.resultRevision});
  }
  return ownData({sources, reports, sourceFields, reportFields, calculations});
}
