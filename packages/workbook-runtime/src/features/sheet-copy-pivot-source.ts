import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import type { PivotSource } from "../model/workbook";

/** Copy source metadata without capturing cells or refreshing retained results.
 * Root selects local sources; external sources remain shared by copied reports. */
export function copySheetPivotSource(source: Immutable<PivotSource>, mapping: {
  readonly sheets: Readonly<Record<string, string>>;
  readonly tables: Readonly<Record<string, string>>;
  readonly pivotSources: Readonly<Record<string, string>>;
  readonly pivotFields: Readonly<Record<string, string>>;
}, budget: CalculationBudget): Immutable<PivotSource> {
  const id = (kind: keyof typeof mapping, previous: string) => {
    budget.charge("maxExpressionSteps", 1 + previous.length);
    const target = Object.hasOwn(mapping[kind], previous) ? mapping[kind][previous] : undefined;
    if (!target || target === previous) throw new TypeError("Missing independent copied Pivot source owner.");
    return target;
  };
  const targetId = id("pivotSources", source.id);
  budget.charge("maxMaterializedCells", 1);
  if (source.kind === "table") return ownData({...source, id: targetId, tableId: id("tables", source.tableId)});
  const sheetId = id("sheets", source.sheetId), seen = new Set<string>();
  const fieldId = (previous: string) => {
    const target = id("pivotFields", previous);
    if (seen.has(target)) throw new TypeError("Duplicate copied Pivot source field identity.");
    budget.charge("maxMaterializedCells", 1);
    seen.add(target);
    return target;
  };
  if (source.kind === "range") return ownData({...source, id: targetId, sheetId, fieldIds: source.fieldIds.map(fieldId)});
  return ownData({...source, id: targetId, sheetId, fields: source.fields.map(field => ({...field, id: fieldId(field.id)}))});
}
