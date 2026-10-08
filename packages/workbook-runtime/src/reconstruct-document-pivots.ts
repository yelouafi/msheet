import {numberBackend, type NumericBackend} from "@msheet/core/numeric";
import type { SpreadsheetTable } from "@msheet/core/types";
import { ownData, type Immutable } from "./internal/owned-data";
import type { CellStore } from "./internal/cell-store";
import type { AuthoredPivot, AuthoredSheet, CalculatedCell, PivotSource } from "./model/workbook";
import type { CalculationBudget } from "./model/calculation-limits";
import { validateDocumentDerivedData } from "./model/document-derived-data";
import { decodeDocumentPivotCalculations } from "./features/document-pivot-calculations";
import { validateDocumentPivotPlacements } from "./features/document-pivot-placements";
import { preparePivotProjection } from "./features/pivot-projection";
import { preparePivotSource } from "./features/pivot-source";

/** Private reconstruction composition. All source reads use decoded cells and
 * the complete generated projection, including upstream Pivot results. Formula
 * dependency reconstruction and cycle checks must still precede publication. */
export function reconstructDocumentPivots(input: {
  readonly results: unknown;
  readonly owners: Readonly<Record<string, Immutable<AuthoredPivot>>>;
  readonly sources: Readonly<Record<string, Immutable<PivotSource>>>;
  readonly sheets: Readonly<Record<string, Immutable<AuthoredSheet>>>;
  readonly calculatedCells: Readonly<Record<string, CellStore<CalculatedCell>>>;
  readonly tables: Readonly<Record<string, Immutable<SpreadsheetTable>>>;
  readonly locale: string;
}, budget: CalculationBudget, numericBackend: NumericBackend = numberBackend) {
  const pivots = decodeDocumentPivotCalculations(input.results, input.owners, input.sources, input.locale, budget, numericBackend);
  validateDocumentPivotPlacements({...input, calculations: pivots}, budget);
  const owners = Object.values(input.owners);
  budget.charge("maxMaterializedCells", owners.length);
  const generated = preparePivotProjection(owners.map(owner => ({id: owner.id, sheetId: owner.sheetId,
    anchor: owner.anchor, layout: pivots[owner.id].layout})), {}, budget);
  const captures = new Map<string, ReturnType<typeof preparePivotSource>>();
  for (const owner of owners) {
    const source = input.sources[owner.sourceId], result = pivots[owner.id];
    // Manual results can deliberately describe older worksheet values. Equal
    // revisions, however, promise agreement even for a manual refresh policy.
    if (source.refreshPolicy === "manual" && result.sourceRevision < source.revision) continue;
    let capture = captures.get(source.id);
    if (!capture) {
      const table = source.kind === "table" ? input.tables[source.tableId] : undefined;
      const sheetId = source.kind !== "table" ? source.sheetId : table?.sheetId;
      capture = preparePivotSource({source, table, sheet: sheetId === undefined ? undefined : input.sheets[sheetId],
        calculatedCells: sheetId === undefined ? null : input.calculatedCells[sheetId] ?? null,
        generated: sheetId === undefined ? undefined : generated[sheetId], budget});
      captures.set(source.id, capture);
    }
    validateDocumentDerivedData(result.sourceSnapshot, capture, budget);
  }
  return ownData({pivots, generated});
}
