import {readAuthoredFormat, type AuthoredFormatSource} from "./authored-format-base";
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
import {createCellTransferRecord} from "./cell-transfer-record";
import {prepareFillRangeGeometry, type FillDirection} from "./fill-range-geometry";
import {readFillSeriesInput, type FillSeriesOptions, type FillSeriesSeed} from "./fill-series-input";

type Fill = {readonly kind: "copy"} | {
  readonly kind: "series";
  readonly options: FillSeriesOptions;
  readonly settings: Immutable<WorkbookSettings>;
  readonly readSeed: (coord: Readonly<CellCoord>, cell: Immutable<AuthoredCell>) => FillSeriesSeed;
};
/** Detached cell participant. The command owner must still compose protection,
 * formula bindings, borders and range rules before publishing the result. */
export function* planFillRangeCells(sheet: AuthoredFormatSource & {readonly cells: CellStore<AuthoredCell>; readonly sourceCells?: CellStore<AuthoredCell>; readonly name: string; readonly rows: number; readonly cols: number},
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
    let run: RectBounds | undefined;
    for (let index = target.topLeft[geometry.axis]; index <= target.bottomRight[geometry.axis]; index++) {
      if (++work % 128 === 0) yield;
      budget.charge("maxCellReads", 1);
      const destination = {row, col, [geometry.axis]: index};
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
        budget.charge("maxExpressionSteps", input.length);
        const parsed = createCellDataFromInput(input, {...fill.settings, numericBackend, format: readAuthoredFormat(sheet, destination.row, destination.col, {present: true, value: cell})});
        content = parsed.source?.kind === "formula" ? {kind: "formula", formula: parsed.input}
          : {kind: "literal", input: parsed.input, value: storeValue(parsed.value), ...(parsed.source ? {source: parsed.source} : {})};
      }
      budget.charge("maxMaterializedCells", 1);
      const previous = readStoredCell(sheet.cells, destination.row, destination.col);
      let next = createCellTransferRecord({operation: fill.kind === "copy" ? "fillCopy" : "fillSeries",
        source: cell, destination: previous.present ? previous.value : undefined, content});
      if (fill.kind === "copy" && next.commentThread && copyCommentThread) next = {...next, commentThread: copyCommentThread(next.commentThread)};
      editor.set(destination.row, destination.col, previous.present && equalData(previous.value, next) ? previous.value : next);
    }
  }
  return yield* finish();
}

export function fillRangeCells(...args: Parameters<typeof planFillRangeCells>) {
  const plan = planFillRangeCells(...args);
  let step = plan.next();
  while (!step.done) step = plan.next();
  return step.value;
}
