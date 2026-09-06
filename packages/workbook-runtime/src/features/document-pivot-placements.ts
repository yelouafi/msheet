import { createPivotGeneratedRegion } from "@msheet/pivot";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CellStore } from "../internal/cell-store";
import type { AuthoredPivot, AuthoredSheet, CalculatedCell, CalculatedPivot, PivotSource } from "../model/workbook";
import type { CalculationBudget } from "../model/calculation-limits";
import { preparePivotPlacement, type PlacedRegion } from "./pivot-placement";

/** Validate all final destinations together. Saved grids must already contain
 * their complete reports; import never silently grows or relocates them. */
export function validateDocumentPivotPlacements(input: {
  readonly owners: Readonly<Record<string, Immutable<AuthoredPivot>>>;
  readonly calculations: Readonly<Record<string, Immutable<Pick<CalculatedPivot, "layout">>>>;
  readonly sources: Readonly<Record<string, Immutable<PivotSource>>>;
  readonly sheets: Readonly<Record<string, Immutable<Pick<AuthoredSheet, "gridRows" | "gridCols" | "cells" | "merges">>>>;
  readonly calculatedCells: Readonly<Record<string, CellStore<CalculatedCell>>>;
  readonly tables: Readonly<Record<string, PlacedRegion>>;
}, budget: CalculationBudget) {
  const owners = Object.values(input.owners), tables = Object.values(input.tables);
  budget.charge("maxMaterializedCells", owners.length + tables.length);
  const regions: PlacedRegion[] = [];
  for (const owner of owners) {
    const sheet = Object.hasOwn(input.sheets, owner.sheetId) ? input.sheets[owner.sheetId] : undefined;
    const layout = Object.hasOwn(input.calculations, owner.id) ? input.calculations[owner.id].layout : undefined;
    if (!sheet || !layout) throw new TypeError("Missing Pivot placement sheet or result.");
    const {row, col} = owner.anchor, {width, height} = layout;
    if (![row, col, width, height].every(value => Number.isSafeInteger(value) && value >= 0)
      || row >= sheet.gridRows || col >= sheet.gridCols
      || !Number.isSafeInteger(row + height) || !Number.isSafeInteger(col + width)
      || width > 0 && height > 0 && (width > sheet.gridCols - col || height > sheet.gridRows - row)) throw new TypeError("Saved Pivot result exceeds its destination grid.");
    if (width && height) regions.push(ownData({id: owner.id, ...createPivotGeneratedRegion(owner.sheetId, owner.anchor, layout)}));
  }
  for (const owner of owners) {
    if (!Object.hasOwn(input.sources, owner.sourceId)) throw new TypeError("Missing Pivot placement source.");
    const source = input.sources[owner.sourceId];
    const sourceRegion = source.kind === "range" ? {id: source.id, sheetId: source.sheetId, range: source.range}
      : source.kind === "region" ? (source.dataRange ? {id: source.id, sheetId: source.sheetId, range: source.dataRange} : null)
        : Object.hasOwn(input.tables, source.tableId) ? input.tables[source.tableId] : null;
    if (!sourceRegion && source.kind === "table") throw new TypeError("Missing Pivot placement source table.");
    const placed = preparePivotPlacement({pivotId: owner.id, sheetId: owner.sheetId, anchor: owner.anchor,
      layout: input.calculations[owner.id].layout, sheet: input.sheets[owner.sheetId],
      calculatedCells: input.calculatedCells[owner.sheetId] ?? null, source: sourceRegion,
      tables, pivots: regions, budget});
    if (placed.status === "rejected") throw new TypeError(placed.message);
  }
  return ownData(regions);
}
