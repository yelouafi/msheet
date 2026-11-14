import {getCellTemporalKind} from "@msheet/formula";
import {planBlankTransferFormats} from "./blank-transfer-formats";
import {axisBaseAt, readAuthoredFormat} from "./authored-format-base";
import {PackedCellCodec} from "../internal/packed-cell-codec";
import type {CellCommentThread} from "@msheet/core/types";
import {numberBackend, type NumericBackend} from "@msheet/core/numeric";
import {createSeriesCellContent} from "./series-cell-content";
import {isArithmeticSeries, type ParsedSeriesInput} from "@msheet/core/autofill-series";
import {CellEditor, readStoredCell, storedCellsInRange, type CellStore} from "../internal/cell-store";
import {equalData} from "../internal/equal-data";
import type {Immutable} from "../internal/owned-data";
import type {CalculationBudget} from "../model/calculation-limits";
import type {AuthoredCell, WorkbookSettings, CellContent} from "../model/workbook";
import {copyCellContent} from "./copy-cell-content";
import {createCellTransferRecord, createFormatOnlyTransferRecord, type CellTransferDestination} from "./cell-transfer-record";
import type {FillRangeGeometry} from "./fill-range-geometry";

/** Capture each complete lane once; mixed/formula/nonarithmetic lanes repeat. */
export function autofillRangeCells(sheet: CellTransferDestination & {cells: CellStore<AuthoredCell>; sourceCells: CellStore<AuthoredCell>; name: string},
  geometry: Immutable<FillRangeGeometry>, settings: Immutable<WorkbookSettings>, budget: CalculationBudget, numericBackend: NumericBackend = numberBackend, copyCommentThread?: (thread: Immutable<CellCommentThread>) => Immutable<CellCommentThread>) {
  const editor = new CellEditor<AuthoredCell>(sheet.cells, new PackedCellCodec<AuthoredCell>()), {target, source, axis} = geometry;
  if (!target) return {...editor.finish(), geometry, transferRanges: []};
  const period = source.bottomRight[axis] - source.topLeft[axis] + 1, other = axis === "row" ? "col" : "row";
  const lanes = new Map<number, ParsedSeriesInput[] | null>();
  const series = (lane: number) => {
    if (lanes.has(lane)) return lanes.get(lane)!;
    budget.charge("maxMaterializedCells", 1);
    const values: ParsedSeriesInput[] = [];
    if (period >= 2) for (let index = source.topLeft[axis]; index <= source.bottomRight[axis]; index++) {
      budget.charge("maxCellReads", 1);
      const coord = {[axis]: index, [other]: lane} as {row: number; col: number};
      const stored = readStoredCell(sheet.sourceCells, coord.row, coord.col);
      const content = stored.present ? stored.value.content : undefined;
      if (content?.kind !== "literal") break;
      // Input spelling belongs to the settings used when the cell was authored.
      // Infer from committed values so later locale changes cannot reinterpret it.
      if (!content.value || typeof content.value !== "object" || content.value.kind !== "number") break;
      const format = readAuthoredFormat({...sheet, cells: sheet.sourceCells}, coord.row, coord.col, stored);
      // Typed elapsed seeds need elapsed stored input. Keep editor/general
      // format inference unchanged, including dates reformatted as General.
      // Stopgap: delete in DUR-a once getCellTemporalKind covers elapsed formats.
      const typedDuration = format?.displayFormat === "[h]:mm:ss"
        && content.source?.kind === "temporal" && content.source.temporalKind === "time";
      const parsed: ParsedSeriesInput = {
        kind: getCellTemporalKind({value: content.value, format}) ?? (typedDuration ? "time" : "number"),
        value: content.value,
      };
      if (values.length && parsed.kind !== values[0].kind) break;
      budget.charge("maxMaterializedCells", 1); values.push(parsed);
    }
    const result = values.length === period && isArithmeticSeries(values.map(value => value.value), numericBackend) ? values : null;
    lanes.set(lane, result); return result;
  };
  const visit = () => budget.charge("maxCellReads", 1);
  for (const [row, col] of storedCellsInRange(sheet.cells, target.topLeft.row, target.topLeft.col, target.bottomRight.row, target.bottomRight.col, visit)) {
    budget.charge("maxMaterializedCells", 1); editor.delete(row, col);
  }
  for (const [row, col, cell] of storedCellsInRange(sheet.sourceCells, source.topLeft.row, source.topLeft.col, source.bottomRight.row, source.bottomRight.col, visit)) {
    const donor = {row, col}, values = series(donor[other]);
    const first = target.topLeft[axis] + ((donor[axis] - target.topLeft[axis]) % period + period) % period;
    for (let index = first; index <= target.bottomRight[axis]; index += period) {
      budget.charge("maxCellReads", 1);
      const destination = {...donor, [axis]: index};
      const sourceBase = readAuthoredFormat({...sheet, cells: sheet.sourceCells}, row, col), destinationAxisBase = axisBaseAt(sheet, destination.row, destination.col);
      const previous = readStoredCell(sheet.cells, destination.row, destination.col);
      const destinationBase = readAuthoredFormat(sheet, destination.row, destination.col, previous);
      let content: Immutable<CellContent>;
      if (values) {
        const step = numericBackend.sub(values[1].value, values[0].value);
        const value = numericBackend.add(values[0].value, numericBackend.mul(step, numericBackend.fromNumber(index - source.topLeft[axis])));
        if (!Number.isFinite(value.value)) throw new RangeError("Autofill series produced a non-finite value.");
        content = createSeriesCellContent({kind: values[0].kind, value}, settings, budget, numericBackend, cell.content?.kind === "literal" ? cell.content.source : undefined);
      } else content = copyCellContent(cell.content, donor, destination, sheet.name, budget);
      let next = createCellTransferRecord({operation: values ? "fillSeries" : "fillCopy", source: cell, destination: previous.present ? previous.value : undefined, content, sourceBase, destinationAxisBase, destinationBase, destinationProtection: sheet.protection});
      if (!values && next.commentThread && copyCommentThread) next = {...next, commentThread: copyCommentThread(next.commentThread)};
      budget.charge("maxMaterializedCells", 1);
      editor.set(destination.row, destination.col, previous.present && equalData(previous.value, next) ? previous.value : next);
    }
  }
  // Align the repeating donor tile with the target, including upward/left fills.
  const offset = ((target.topLeft[axis] - source.topLeft[axis]) % period + period) % period;
  // Split at the wrap so each helper call retains the same periodic mapping.
  const firstLength = offset ? Math.min(period - offset, target.bottomRight[axis] - target.topLeft[axis] + 1) : 0;
  const segments = firstLength ? [
    {from: {...source, topLeft: {...source.topLeft, [axis]: source.topLeft[axis] + offset}},
      to: {...target, bottomRight: {...target.bottomRight, [axis]: target.topLeft[axis] + firstLength - 1}}},
    ...(target.topLeft[axis] + firstLength <= target.bottomRight[axis] ? [{from: source, to: {...target, topLeft: {...target.topLeft, [axis]: target.topLeft[axis] + firstLength}}}] : []),
  ] : [{from: source, to: target}];
  for (const {from, to} of segments) for (const cell of planBlankTransferFormats({...sheet, cells: sheet.sourceCells}, sheet, from, to, budget))
    if (cell.format !== undefined) editor.set(cell.row, cell.col, createFormatOnlyTransferRecord(cell.format));
  return {...editor.finish(), geometry, transferRanges: [target]};
}
