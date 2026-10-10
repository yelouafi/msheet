import { CellStoreBuilder } from "../internal/cell-store-builder";
import { storedCells, type CellStore } from "../internal/cell-store";
import type { CalculationBudget } from "../model/calculation-limits";

type SpillExtent = { readonly height: number; readonly width: number };

/** The spills a version holds, with one worksheet's anchors moved by a structural edit. A held
 * rectangle follows its anchor and keeps its size (the formula is evaluated again afterwards); an
 * anchor that has no destination holds nothing. Other worksheets keep theirs. */
export function* planMovedSpillClaims(anchors: Readonly<Record<string, CellStore<SpillExtent>>>, sheetId: string,
  map: (cell: { readonly row: number; readonly col: number }) => { readonly row: number; readonly col: number } | null,
  budget: CalculationBudget): Generator<void, Record<string, CellStore<SpillExtent>>, unknown> {
  const moved = new CellStoreBuilder<SpillExtent>();
  let work = 0;
  for (const [row, col, extent] of storedCells(anchors[sheetId] ?? null)) {
    budget.charge("maxCellReads", 1);
    if (++work % 128 === 0) yield;
    const destination = map({ row, col });
    if (destination) moved.add(destination.row, destination.col, extent);
  }
  return { ...anchors, [sheetId]: yield* moved.planFinish() };
}
