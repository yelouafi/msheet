import {axisBaseAt, readAuthoredFormat} from "./authored-format-base";
import {planBlankTransferFormats} from "./blank-transfer-formats";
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
import {createCellTransferRecord, createFormatOnlyTransferRecord, type CellTransferDestination} from "./cell-transfer-record";

type SheetCells = CellTransferDestination & {readonly cells: CellStore<AuthoredCell>; readonly rows: number; readonly cols: number; readonly defaultTextColor?: ColorSpec};
/** Authored-cell participant only. The root must compose protection, generated
 * ownership, formula bindings and range metadata before publishing these edits. */
export function* planCopyRangeCells(source: SheetCells & {readonly name: string; readonly formulaHyperlinkCells?: readonly Immutable<CellCoord>[]}, destination: SheetCells,
  bounds: Immutable<RectBounds>, start: Readonly<CellCoord>, budget: CalculationBudget,
  blank?: {readonly blankBounds: Immutable<RectBounds>; readonly blankTarget: Immutable<RectBounds>}) {
  const formulaLinks = new Set<string>();
  for (const cell of source.formulaHyperlinkCells ?? []) {
    budget.charge("maxMaterializedCells", 1); formulaLinks.add(`${cell.row}:${cell.col}`);
  }
  const {from, through, end} = getCopyRangeGeometry(source, destination, bounds, start);
  let work = 0;
  const editor = new CellEditor<AuthoredCell>(destination.cells, new PackedCellCodec<AuthoredCell>());
  if (source.cells === destination.cells && source.rowFormats === destination.rowFormats && source.columnFormats === destination.columnFormats && from.row === start.row && from.col === start.col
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
    const next = createCellTransferRecord({operation: "copy", source: cell, destination: previous.present ? previous.value : undefined, content,
      sourceBase: copyDefaultText(readAuthoredFormat(source, row, col), source.defaultTextColor, destination.defaultTextColor, !!cell.hyperlink || formulaLinks.has(`${row}:${col}`)), destinationAxisBase: axisBaseAt(destination, target.row, target.col),
      destinationBase: readAuthoredFormat(destination, target.row, target.col, previous), destinationProtection: destination.protection});
    editor.set(target.row, target.col, previous.present && equalData(previous.value, next) ? previous.value : next);
  }
  for (const cell of planBlankTransferFormats(source, destination, blank?.blankBounds ?? bounds, blank?.blankTarget ?? {topLeft: start, bottomRight: end}, budget,
    format => copyDefaultText(format, source.defaultTextColor, destination.defaultTextColor))) {
    if (++work % 128 === 0) yield;
    if (cell.format !== undefined) editor.set(cell.row, cell.col, createFormatOnlyTransferRecord(cell.format));
  }
  return yield* editor.planFinish();
}

export function copyRangeCells(...args: Parameters<typeof planCopyRangeCells>) {
  const plan = planCopyRangeCells(...args);
  let step = plan.next();
  while (!step.done) step = plan.next();
  return step.value;
}
