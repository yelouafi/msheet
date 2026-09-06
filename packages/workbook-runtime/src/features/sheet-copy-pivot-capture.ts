import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculatedPivot } from "../model/workbook";
import type { CalculationBudget } from "../model/calculation-limits";

type Capture = CalculatedPivot["sourceSnapshot"];
/** Preserve exact captured rows and values. The field map is source-specific and
 * spans current and retired fields; it must also drive the copied definition. */
export function copySheetPivotCapture(capture: Immutable<Capture>, destination: {
  readonly sourceId: string; readonly sheetId: string;
  readonly fields: Readonly<Record<string, string>>; readonly tables: Readonly<Record<string, string>>;
}, budget: CalculationBudget): Immutable<Capture> {
  if (!destination.sourceId || destination.sourceId === capture.source.id || !destination.sheetId)
    throw new TypeError("Invalid copied Pivot capture owner.");
  const field = (id: string) => {
    budget.charge("maxExpressionSteps", 1 + id.length);
    const target = Object.hasOwn(destination.fields, id) ? destination.fields[id] : undefined;
    if (!target || target === id) throw new TypeError("Missing copied Pivot capture field.");
    return target;
  };
  const source = capture.source;
  budget.charge("maxMaterializedCells", 2 + capture.fields.length + capture.records.length
    + (source.kind === "range" ? source.fieldIds.length : source.kind === "region" ? source.fields.length : 0));
  // A retired table ID is provenance, not a live table reference. Remap when the
  // table itself was copied; retain it when only a later region owner survives.
  const copiedSource = source.kind === "table"
    ? {...source, id: destination.sourceId, tableId: Object.hasOwn(destination.tables, source.tableId) ? destination.tables[source.tableId]! : source.tableId}
    : source.kind === "range"
      ? {...source, id: destination.sourceId, sheetId: destination.sheetId, fieldIds: source.fieldIds.map(field)}
      : {...source, id: destination.sourceId, sheetId: destination.sheetId, fields: source.fields.map(value => ({...value, id: field(value.id)}))};
  const ids = new Set<string>();
  const fields = capture.fields.map(value => {
    const id = field(value.id);
    if (ids.has(id)) throw new TypeError("Duplicate copied Pivot capture field.");
    ids.add(id);
    return {...value, id};
  });
  const records = capture.records.map(record => {
    const copy: Record<string, (typeof record)[string]> = Object.create(null);
    for (const [id, value] of Object.entries(record)) {
      budget.charge("maxCellReads", 1);
      budget.charge("maxMaterializedCells", 1);
      copy[field(id)] = value;
    }
    return copy;
  });
  return ownData({...capture, source: copiedSource, sheetId: destination.sheetId, fields, records});
}
