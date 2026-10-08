import {numberBackend, type NumericBackend} from "@msheet/core/numeric";
import { ErrorType, SpreadsheetError } from "@msheet/core/errors";
import type { CellValue } from "@msheet/core/types";
import { createPivotSemanticLookupIndex, resolvePivotDataQuery, type PivotDataQuery, type PivotDataQueryState, type PivotResult } from "@msheet/pivot";
import type { AuthoredPivot, CalculatedPivot } from "../model/workbook";
import type { Immutable } from "../internal/owned-data";
import { restoreDomainData } from "../model/domain-data";
import type { CalculationBudget } from "../model/calculation-limits";

/** Invocation-local lookups over retained semantic results, never source cells. */
export function createPivotDataResolver(owners: Readonly<Record<string, Immutable<AuthoredPivot>>>,
  results: Readonly<Record<string, Immutable<CalculatedPivot>>>, budget: CalculationBudget, locale: string, numericBackend: NumericBackend = numberBackend) {
  const cache = new Map<string, PivotDataQueryState>();
  return (sheetId: string, row: number, col: number, query: PivotDataQuery): CellValue => {
    if (!Number.isSafeInteger(row) || !Number.isSafeInteger(col) || row < 0 || col < 0) return new SpreadsheetError(ErrorType.REF);
    let id: string | undefined;
    for (const owner of Object.values(owners)) {
      budget.charge("maxCellReads", 1);
      const layout = results[owner.id]?.layout;
      if (owner.sheetId === sheetId && layout && row >= owner.anchor.row && col >= owner.anchor.col
        && row < owner.anchor.row + layout.height && col < owner.anchor.col + layout.width) {id = owner.id; break;}
    }
    if (!id) return new SpreadsheetError(ErrorType.REF);
    const retained = results[id];
    let state = cache.get(id);
    if (!state) {
      const cellCount = retained.result.cells.length + retained.result.groupCells.length;
      budget.charge("maxMaterializedCells", cellCount + retained.sourceSnapshot.fields.length + retained.fields.length);
      let members = 0;
      for (const cells of [retained.result.cells, retained.result.groupCells])
        for (const cell of cells) members += cell.coordinates.row.length + cell.coordinates.column.length;
      budget.charge("maxDependencyEdges", members + retained.result.measures.length * retained.fields.length);
      const result = restoreDomainData<PivotResult>(retained.result);
      const originals = new Map(retained.sourceSnapshot.fields.map(field => [field.id, field]));
      const sourceFields = restoreDomainData(retained.fields).map(field => {
        budget.charge("maxCellReads", 1);
        const original = originals.get(field.dateGrouping?.sourceFieldId ?? field.numericGrouping?.sourceFieldId ?? field.manualGrouping?.sourceFieldId ?? field.id);
        if (!original) throw new TypeError("Computed Pivot field has no captured source field.");
        return {...field, kind: field.kind ?? original.kind, sourceColumn: original.sourceColumn};
      });
      const semanticIndex = createPivotSemanticLookupIndex(result, sourceFields, {numericBackend: numericBackend, locale});
      state = {pivotTableId: id, result, sourceFields, semanticIndex}; cache.set(id, state);
    }
    budget.charge("maxDependencyEdges", Math.max(1, query.items?.length ?? 0) * state.semanticIndex!.semanticCellCount);
    const resolved = resolvePivotDataQuery(state, query, {numericBackend: numericBackend, locale});
    if (resolved.ok) return resolved.value;
    const fieldError = resolved.error.code === "unknownField" || resolved.error.code === "ambiguousField" || resolved.error.code === "duplicateField";
    return new SpreadsheetError(fieldError ? ErrorType.VALUE : ErrorType.REF, resolved.error.message);
  };
}
