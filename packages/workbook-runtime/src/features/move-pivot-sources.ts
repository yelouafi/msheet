import type {PivotSource} from "../model/workbook";
import type {CalculationBudget} from "../model/calculation-limits";
import {ownData, type Immutable} from "../internal/owned-data";
import {equalData} from "../internal/equal-data";
import {moveDirectRangeReference, type DirectRangeMove} from "./move-direct-reference";

/** Move physical source references without recapturing Pivot results or advancing
 * revisions. The settled root owns revisions and manual/automatic refresh policy.
 * Explicit region headers and data must still fit one shared field geometry. */
export function movePivotSources(current: Readonly<Record<string, Immutable<PivotSource>>>, move: DirectRangeMove,
  budget: CalculationBudget) {
  const result: Record<string, Immutable<PivotSource>> = Object.create(null);
  let changed = false;
  for (const id in current) {
    if (!Object.hasOwn(current, id)) continue;
    budget.charge("maxCellReads", 1); budget.charge("maxMaterializedCells", 1);
    const source = current[id]; result[id] = source;
    switch (source.kind) {
      case "table": continue;
      case "range": case "region": break;
      default: {const unexpected: never = source; throw new TypeError(`Unknown moved Pivot source: ${String(unexpected)}`);}
    }
    if (source.sheetId !== move.sourceSheetId) continue;
    if (source.kind === "range") {
      const next = moveDirectRangeReference(source, move, budget);
      if (!equalData(next, source)) {
        const projected = {...source, ...next};
        if (!equalData(projected, source)) {result[id] = ownData(projected); changed = true;}
      }
      continue;
    }
    if (!source.dataRange && source.headerRow === null) continue;
    if (!source.fields.length) throw new TypeError("A Pivot region requires fields.");
    budget.charge("maxMaterializedCells", source.fields.length);
    const data = source.dataRange ? moveDirectRangeReference({sheetId: source.sheetId, range: source.dataRange}, move, budget) : undefined;
    const offset = data && source.dataRange ? data.range.start.col - source.dataRange.start.col : 0;
    let sheetId = data?.sheetId, headerRow: number | null = null;
    const columns = new Set<number>();
    const fields = source.fields.map(field => {
      budget.charge("maxCellReads", 1);
      let sourceColumn = field.sourceColumn + offset;
      if (source.headerRow !== null) {
        const point = {row: source.headerRow, col: field.sourceColumn};
        const header = moveDirectRangeReference({sheetId: source.sheetId, range: {start: point, end: point}}, move, budget);
        sheetId ??= header.sheetId;
        if (header.sheetId !== sheetId || headerRow !== null && headerRow !== header.range.start.row
          || data && sourceColumn !== header.range.start.col)
          throw new TypeError("Moved Pivot header and data no longer share one source geometry.");
        headerRow = header.range.start.row;
        sourceColumn = header.range.start.col;
      }
      if (columns.has(sourceColumn)) throw new TypeError("Moved Pivot fields overlap one source column.");
      budget.charge("maxMaterializedCells", 1); columns.add(sourceColumn);
      return sourceColumn === field.sourceColumn ? field : {...field, sourceColumn};
    });
    if (data && headerRow !== null && headerRow >= data.range.start.row && headerRow <= data.range.end.row)
      throw new TypeError("Moved Pivot header overlaps its data rows.");
    const next = {...source, sheetId: sheetId ?? source.sheetId, fields, headerRow, dataRange: data?.range ?? null};
    if (!equalData(next, source)) {result[id] = ownData(next); changed = true;}
  }
  return changed ? ownData(result) : current;
}
