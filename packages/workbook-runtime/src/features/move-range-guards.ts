import {packCellKey, type CellKey} from "@msheet/core/cell-address";
import {doBoundsIntersect, isBoundsContained, normalizeBounds, type RectBounds} from "@msheet/core/bounds";
import type {CellCoord, CellRange} from "@msheet/core/types";
import {readStoredCell, storedCellsInRange, type CellStore} from "../internal/cell-store";
import type {Immutable} from "../internal/owned-data";
import type {CalculatedCell} from "../model/workbook";
import type {GeneratedSheet} from "../model/generated-sheet";
import type {CalculationBudget} from "../model/calculation-limits";
import {validateCopyRangeOwners} from "./copy-range-guards";

type Sheet = {readonly id: string; readonly rows: number; readonly cols: number; readonly merges: Readonly<Record<string, Immutable<CellRange>>>;
  readonly filters?: Readonly<Record<string, {readonly range: Immutable<CellRange>; readonly hasHeaders?: boolean; readonly hasTotals?: boolean}>>;
  readonly calculated: CellStore<CalculatedCell>; readonly generated?: Immutable<GeneratedSheet>};

/** Move-specific source ownership in addition to normal overwrite guards. A
 * source spill must move as a complete reference footprint; Pivot output cannot
 * be removed through authored-cell movement. Table source containers cannot
 * be detached by a range cut. Destination table writes and protection settle separately. */
export function validateMoveRangeOwners(source: Sheet, destination: Sheet, bounds: Immutable<RectBounds>,
  start: Readonly<CellCoord>, budget: CalculationBudget,
  tables: Readonly<Record<string, {readonly sheetId: string; readonly range: Immutable<CellRange>}>>,
  wholeRows = false) {
  validateCopyRangeOwners(source, destination, bounds, start, budget);
  for (const id in tables) if (Object.hasOwn(tables, id)) {
    budget.charge("maxCellReads", 1);
    const table = tables[id];
    if (table.sheetId === source.id && doBoundsIntersect(bounds, normalizeBounds(table.range)))
      throw new TypeError("Range move source intersects a table.");
  }
  const target = {topLeft: start, bottomRight: {row: start.row + bounds.bottomRight.row - bounds.topLeft.row,
    col: start.col + bounds.bottomRight.col - bounds.topLeft.col}};
  for (const sheet of source.id === destination.id ? [source] : [source, destination]) {
    for (const filter of Object.values(sheet.filters ?? {})) {
      budget.charge("maxCellReads", 1);
      const region = normalizeBounds(filter.range);
      if (!(sheet.id === source.id && doBoundsIntersect(bounds, region))
        && !(sheet.id === destination.id && doBoundsIntersect(target, region))) continue;
      const body = {topLeft: {...region.topLeft, row: region.topLeft.row + (filter.hasHeaders ? 1 : 0)},
        bottomRight: {...region.bottomRight, row: region.bottomRight.row - (filter.hasTotals ? 1 : 0)}};
      if (wholeRows) {
        // Whole-row metadata follows the cut independently on each sheet. Only
        // body rows may participate; headers and totals keep their owner guards.
        for (const moved of [sheet.id === source.id ? bounds : undefined, sheet.id === destination.id ? target : undefined]) {
          if (moved && doBoundsIntersect(moved, region)
            && (moved.topLeft.row < body.topLeft.row || moved.bottomRight.row > body.bottomRight.row))
            throw new TypeError("Whole-row filter moves must stay inside the filter body.");
        }
      } else if (source.id !== destination.id || !isBoundsContained(body, bounds) || !isBoundsContained(body, target))
        throw new TypeError("Worksheet filter moves require source and destination wholly inside the same filter body; headers, totals, boundary crossings and cross-sheet moves are unsupported.");
    }
  }
  for (const region of source.generated?.regions ?? []) {
    budget.charge("maxCellReads", 1);
    if (doBoundsIntersect(bounds, normalizeBounds(region.range)))
      throw new TypeError("Range move source intersects a generated Pivot result.");
  }
  const checked = new Set<CellKey>();
  for (const [row, col, cell] of storedCellsInRange(source.calculated, bounds.topLeft.row, bounds.topLeft.col,
    bounds.bottomRight.row, bounds.bottomRight.col, () => budget.charge("maxCellReads", 1))) {
    if (!cell.spill) continue;
    const anchor = cell.spill.kind === "anchor" ? {row, col} : cell.spill.anchor;
    const key = packCellKey(anchor.row, anchor.col);
    if (checked.has(key)) continue;
    budget.charge("maxCellReads", 1);
    const owner = readStoredCell(source.calculated, anchor.row, anchor.col);
    const spill = owner.present ? owner.value.spill : undefined;
    if (spill?.kind !== "anchor" || !isBoundsContained(bounds, {topLeft: anchor,
      bottomRight: {row: anchor.row + spill.height - 1, col: anchor.col + spill.width - 1}}))
      throw new TypeError("Range move source must contain the complete spill footprint.");
    budget.charge("maxMaterializedCells", 1); checked.add(key);
  }
}
