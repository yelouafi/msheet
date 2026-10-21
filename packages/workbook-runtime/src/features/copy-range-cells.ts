import {copyDefaultText} from "./copy-default-text";
import {colorSpecsEqual, type ColorSpec} from "@msheet/core/colors";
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

type SheetCells = {readonly cells: CellStore<AuthoredCell>; readonly rows: number; readonly cols: number; readonly defaultTextColor?: ColorSpec};
/** Authored-cell participant only. The root must compose protection, generated
 * ownership, formula bindings and range metadata before publishing these edits. */
export function* planCopyRangeCells(source: SheetCells & {readonly name: string; readonly formulaHyperlinkCells?: readonly Immutable<CellCoord>[]}, destination: SheetCells,
  bounds: Immutable<RectBounds>, start: Readonly<CellCoord>, budget: CalculationBudget) {
  const formulaLinks = new Set<string>();
  for (const cell of source.formulaHyperlinkCells ?? []) {
    budget.charge("maxMaterializedCells", 1); formulaLinks.add(`${cell.row}:${cell.col}`);
  }
  const {from, through, end} = getCopyRangeGeometry(source, destination, bounds, start);
  let work = 0;
  const editor = new CellEditor<AuthoredCell>(destination.cells, new PackedCellCodec<AuthoredCell>());
  if (source.cells === destination.cells && from.row === start.row && from.col === start.col
    && colorSpecsEqual(source.defaultTextColor ?? "#000000", destination.defaultTextColor ?? "#000000")) return yield* editor.planFinish();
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
    const format = copyDefaultText(next.format, source.defaultTextColor, destination.defaultTextColor, !!cell.hyperlink || formulaLinks.has(`${row}:${col}`));
    const formatted = format === next.format ? next : {...next, format};
    editor.set(target.row, target.col, previous.present && equalData(previous.value, formatted) ? previous.value : formatted);
  }
  if (!colorSpecsEqual(source.defaultTextColor ?? "#000000", destination.defaultTextColor ?? "#000000")) {
    const area = (through.row - from.row + 1) * (through.col - from.col + 1);
    budget.charge("maxCellReads", area);
    for (let row = from.row; row <= through.row; row++) for (let col = from.col; col <= through.col; col++) {
      if (++work % 128 === 0) yield;
      if (readStoredCell(source.cells, row, col).present) continue;
      budget.charge("maxMaterializedCells", 1);
      editor.set(start.row + row - from.row, start.col + col - from.col, {content: {kind: "literal", input: "", value: null},
        format: copyDefaultText(undefined, source.defaultTextColor, destination.defaultTextColor)});
    }
  }
  return yield* editor.planFinish();
}

export function copyRangeCells(...args: Parameters<typeof planCopyRangeCells>) {
  const plan = planCopyRangeCells(...args);
  let step = plan.next();
  while (!step.done) step = plan.next();
  return step.value;
}
