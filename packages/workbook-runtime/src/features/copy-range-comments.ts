import {PackedCellCodec} from "../internal/packed-cell-codec";
import type {CellCommentThread} from "@msheet/core/types";
import type {RectBounds} from "@msheet/core/bounds";
import type {AuthoredCell} from "../model/workbook";
import type {CalculationBudget} from "../model/calculation-limits";
import type {Immutable} from "../internal/owned-data";
import {CellEditor, storedCellsInRange, type CellStore} from "../internal/cell-store";
import {createCopiedCommentIdentities} from "./copied-comment-identities";

/** Prepare identities on detached source coordinates before placement. The
 * resident iterator stays lazy when the source contains no comment threads. */
export function prepareCopyRangeComments(source: CellStore<AuthoredCell>, bounds: Immutable<RectBounds>,
  resident: Iterable<Immutable<CellCommentThread>>, budget: CalculationBudget) {
  const entries: {row: number; col: number; cell: Immutable<AuthoredCell>; thread: Immutable<CellCommentThread>}[] = [];
  for (const [row, col, cell] of storedCellsInRange(source, bounds.topLeft.row, bounds.topLeft.col, bounds.bottomRight.row, bounds.bottomRight.col,
    () => budget.charge("maxCellReads", 1))) {
    if (!cell.commentThread) continue;
    budget.charge("maxMaterializedCells", 1); entries.push({row, col, cell, thread: cell.commentThread});
  }
  if (!entries.length) return source;
  const rebase = createCopiedCommentIdentities(resident, entries.map(entry => entry.thread), budget), editor = new CellEditor<AuthoredCell>(source, new PackedCellCodec<AuthoredCell>());
  for (const entry of entries) editor.set(entry.row, entry.col, {...entry.cell, commentThread: rebase(entry.thread)});
  return editor.finish().cells;
}
