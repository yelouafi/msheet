import {freezeRunFonts, promoteFirstRunFont, rewriteTextRunSpan} from "../model/rich-cell-text";
import {createSeriesCellContent} from "./series-cell-content";
import {planBlankTransferFormats} from "./blank-transfer-formats";
import {axisBaseAt, readAuthoredFormat} from "./authored-format-base";
import {PackedCellCodec} from "../internal/packed-cell-codec";
import type {CellCommentThread} from "@msheet/core/types";
import {numberBackend, type NumericBackend} from "@msheet/core/numeric";
import {createCellDataFromInput} from "@msheet/formula-language";
import type {RectBounds} from "@msheet/core/bounds";
import type {CellCoord, CellRange} from "@msheet/core/types";
import {CellEditor, readStoredCell, storedCellsInRange, type CellStore} from "../internal/cell-store";
import {equalData} from "../internal/equal-data";
import {ownData, type Immutable} from "../internal/owned-data";
import type {CalculationBudget} from "../model/calculation-limits";
import type {AuthoredCell, CellContent, WorkbookSettings} from "../model/workbook";
import {storeValue} from "../model/value";
import {copyCellContent} from "./copy-cell-content";
import {createCellTransferRecord, createFormatOnlyTransferRecord, settleCellTransferFormat, type CellTransferDestination} from "./cell-transfer-record";
import {prepareFillRangeGeometry, type FillDirection} from "./fill-range-geometry";
import {readFillSeriesInput, readTextNumberSpan, type FillSeriesOptions, type FillSeriesSeed} from "./fill-series-input";

type Fill = {readonly kind: "copy"} | {
  readonly kind: "series";
  readonly options: FillSeriesOptions;
  readonly settings: Immutable<WorkbookSettings>;
  readonly readSeed: (coord: Readonly<CellCoord>, cell: Immutable<AuthoredCell>) => FillSeriesSeed;
};
/** Detached cell participant. The command owner must still compose protection,
 * formula bindings, borders and range rules before publishing the result. */
export function* planFillRangeCells(sheet: CellTransferDestination & {readonly cells: CellStore<AuthoredCell>; readonly sourceCells?: CellStore<AuthoredCell>; readonly name: string; readonly rows: number; readonly cols: number},
  range: Immutable<CellRange>, direction: FillDirection, fill: Fill, budget: CalculationBudget, numericBackend: NumericBackend = numberBackend, copyCommentThread?: (thread: Immutable<CellCommentThread>) => Immutable<CellCommentThread>) {
  let work = 0;
  const geometry = prepareFillRangeGeometry(range, direction, sheet, budget);
  const editor = new CellEditor<AuthoredCell>(sheet.cells, new PackedCellCodec<AuthoredCell>()), target = geometry.target;
  const transferRanges: RectBounds[] = [];
  function* finish() {return {...(yield* editor.planFinish()), geometry, transferRanges: ownData(transferRanges)};}
  if (!target) return yield* finish();
  // Copy applies to blank cells too, even when no authored data changes.
  if (fill.kind === "copy") transferRanges.push(target);
  const visit = () => budget.charge("maxCellReads", 1);
  if (fill.kind === "copy") {
    // Clear only stored targets: empty source lanes do not enumerate blank space.
    for (const [row, col] of storedCellsInRange(sheet.cells, target.topLeft.row, target.topLeft.col,
      target.bottomRight.row, target.bottomRight.col, visit)) {
      if (++work % 128 === 0) yield;
      budget.charge("maxMaterializedCells", 1); editor.delete(row, col);
    }
  }
  const source = geometry.source;
  for (const [row, col, cell] of storedCellsInRange(sheet.sourceCells === undefined ? sheet.cells : sheet.sourceCells, source.topLeft.row, source.topLeft.col,
    source.bottomRight.row, source.bottomRight.col, visit)) {
    if (++work % 128 === 0) yield;
    const seed = fill.kind === "series" ? fill.readSeed({row, col}, cell) : null;
    const sourceBase = readAuthoredFormat({...sheet, cells: sheet.sourceCells === undefined ? sheet.cells : sheet.sourceCells}, row, col);
    let run: RectBounds | undefined;
    for (let index = target.topLeft[geometry.axis]; index <= target.bottomRight[geometry.axis]; index++) {
      if (++work % 128 === 0) yield;
      budget.charge("maxCellReads", 1);
      const destination = {row, col, [geometry.axis]: index};
      const destinationAxisBase = axisBaseAt(sheet, destination.row, destination.col);
      const previous = readStoredCell(sheet.cells, destination.row, destination.col);
      const destinationBase = readAuthoredFormat(sheet, destination.row, destination.col, previous);
      let content: Immutable<CellContent>;
      if (fill.kind === "copy") content = copyCellContent(cell.content, {row, col}, destination, sheet.name, budget);
      else {
        const input = readFillSeriesInput(seed!, Math.abs(index - geometry.sourceIndex), fill.options, fill.settings, budget, numericBackend);
        if (input === null) { run = undefined; continue; }
        if (run) run.bottomRight[geometry.axis] = index;
        else {
          budget.charge("maxMaterializedCells", 1);
          run = {topLeft: {...destination}, bottomRight: {...destination}}; transferRanges.push(run);
        }
        if (typeof input !== "string") content = createSeriesCellContent(input, fill.settings, budget, numericBackend, cell.content?.kind === "literal" ? cell.content.source : undefined);
        else {
          budget.charge("maxExpressionSteps", input.length);
          const format = settleCellTransferFormat({sourceBase, destinationAxisBase, destinationBase, destinationProtection: sheet.protection}) ?? destinationAxisBase;
          const parsed = createCellDataFromInput(input, {...fill.settings, numericBackend, format});
          // Rich runs cover the value without editor apostrophe syntax. Plain
          // cells retain the existing parser value, including its spelling.
          const value = cell.content.kind === "literal" && cell.content.runs && input.startsWith("'") ? input.slice(1) : parsed.value;
          content = parsed.source?.kind === "formula" ? {kind: "formula", formula: parsed.input}
            : {kind: "literal", input: parsed.input, value: storeValue(value), ...(parsed.source ? {source: parsed.source} : {})};
        }
      }
      budget.charge("maxMaterializedCells", 1);
      let seriesBase = sourceBase;
      if (fill.kind === "series" && cell.content.kind === "literal" && cell.content.runs) {
        const span = readTextNumberSpan(cell.content.input);
        const offset = typeof cell.content.value === "string" && cell.content.input === "'" + cell.content.value ? 1 : 0;
        const carried = fill.options.seriesType === "text-number" && span
          ? rewriteTextRunSpan(cell.content, content, span.start - offset, span.end - offset) : undefined;
        if (carried) content = carried;
        else seriesBase = promoteFirstRunFont(cell.content, sourceBase);
      }
      let next = createCellTransferRecord({operation: fill.kind === "copy" ? "fillCopy" : "fillSeries",
        source: cell, destination: previous.present ? previous.value : undefined, content, sourceBase: seriesBase, destinationAxisBase, destinationBase, destinationProtection: sheet.protection});
      if (fill.kind === "copy" && next.commentThread && copyCommentThread) next = {...next, commentThread: copyCommentThread(next.commentThread)};
      editor.set(destination.row, destination.col, previous.present && equalData(previous.value, next) ? previous.value : next);
    }
  }
  const blankLanes = new Map<number, RectBounds>(), other = geometry.axis === "row" ? "col" : "row";
  for (const cell of planBlankTransferFormats({...sheet, cells: sheet.sourceCells === undefined ? sheet.cells : sheet.sourceCells}, sheet, source, target, budget)) {
    if (++work % 128 === 0) yield;
    if (fill.kind === "series") {
      // Blank lanes transfer format without generating series content. Include
      // their coverage in the command owner's protection and publication plan.
      const previous = readStoredCell(sheet.cells, cell.row, cell.col);
      if (previous.present) {
        const {format: _format, ...rest} = previous.value;
        rest.content = freezeRunFonts(rest.content, readAuthoredFormat(sheet, cell.row, cell.col, previous), cell.format ?? axisBaseAt(sheet, cell.row, cell.col));
        editor.set(cell.row, cell.col, cell.format === undefined ? rest : {...rest, format: cell.format});
      } else if (cell.format !== undefined) editor.set(cell.row, cell.col, createFormatOnlyTransferRecord(cell.format));
      const run = blankLanes.get(cell[other]);
      if (run && run.bottomRight[geometry.axis] + 1 === cell[geometry.axis]) run.bottomRight[geometry.axis] = cell[geometry.axis];
      else {
        budget.charge("maxMaterializedCells", 1);
        const next = {topLeft: {row: cell.row, col: cell.col}, bottomRight: {row: cell.row, col: cell.col}};
        blankLanes.set(cell[other], next); transferRanges.push(next);
      }
    } else if (cell.format !== undefined) editor.set(cell.row, cell.col, createFormatOnlyTransferRecord(cell.format));
  }
  return yield* finish();
}

export function fillRangeCells(...args: Parameters<typeof planFillRangeCells>) {
  const plan = planFillRangeCells(...args);
  let step = plan.next();
  while (!step.done) step = plan.next();
  return step.value;
}
