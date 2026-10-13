import {PackedCellCodec} from "../internal/packed-cell-codec";
import {getCopyRangeGeometry} from "./copy-range-geometry";
import type {RectBounds} from "@msheet/core/bounds";
import type {CellCoord} from "@msheet/core/types";
import {CellEditor, readStoredCell, storedCellsInRange, type CellStore} from "../internal/cell-store";
import {equalData} from "../internal/equal-data";
import type {AuthoredCell} from "../model/workbook";
import type {CalculationBudget} from "../model/calculation-limits";
import type {Immutable} from "../internal/owned-data";
import {copyCellContent} from "./copy-cell-content";
import {createCellTransferRecord} from "./cell-transfer-record";

type SheetCells = {readonly cells: CellStore<AuthoredCell>; readonly rows: number; readonly cols: number};
/** Authored-cell participant only. The root must compose protection, generated
 * ownership, formula bindings and range metadata before publishing these edits. */
export function* planCopyRangeCells(source: SheetCells & {readonly name: string}, destination: SheetCells,
  bounds: Immutable<RectBounds>, start: Readonly<CellCoord>, budget: CalculationBudget) {
  const {from, through, end} = getCopyRangeGeometry(source, destination, bounds, start);
  let work = 0;
  const editor = new CellEditor<AuthoredCell>(destination.cells, new PackedCellCodec<AuthoredCell>());
  if (source.cells === destination.cells && from.row === start.row && from.col === start.col) return yield* editor.planFinish();
  const visit = () => budget.charge("maxCellReads", 1);
  // Both traversals retain the original source, so overlapping copies cannot
  // read their own provisional writes. Source blanks erase prior destination data.
  for (const [row, col] of storedCellsInRange(destination.cells, start.row, start.col, end.row, end.col, visit)) {
    if (++work % 128 === 0) yield;
    budget.charge("maxMaterializedCells", 1); editor.delete(row, col);
  }
  for (const [row, col, cell] of storedCellsInRange(source.cells, from.row, from.col, through.row, through.col, visit)) {
    if (++work % 128 === 0) yield;
    const target = {row: start.row + row - from.row, col: start.col + col - from.col};
    budget.charge("maxCellReads", 1); budget.charge("maxMaterializedCells", 1);
    const previous = readStoredCell(destination.cells, target.row, target.col);
    const content = copyCellContent(cell.content, {row, col}, target, source.name, budget);
    const next = createCellTransferRecord({operation: "copy", source: cell, destination: previous.present ? previous.value : undefined, content});
    editor.set(target.row, target.col, previous.present && equalData(previous.value, next) ? previous.value : next);
  }
  return yield* editor.planFinish();
}

export function copyRangeCells(...args: Parameters<typeof planCopyRangeCells>) {
  const plan = planCopyRangeCells(...args);
  let step = plan.next();
  while (!step.done) step = plan.next();
  return step.value;
}
