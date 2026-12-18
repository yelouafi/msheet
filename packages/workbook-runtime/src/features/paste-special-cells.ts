import {freezeRunFonts, promoteAndSettle, promoteFirstRunFont} from "../model/rich-cell-text";
import {equalLiteralText} from "../model/equal-literal-text";
import type {RectBounds} from "@msheet/core/bounds";
import {literal} from "./literal-cell-content";
import {planBlankTransferFormats} from "./blank-transfer-formats";
import {capturedFormatSource} from "./captured-axis-formats";
import {axisBaseAt, readAuthoredFormat} from "./authored-format-base";
import {createCellTransferRecord, type CellTransferDestination} from "./cell-transfer-record";
import {copyDefaultText} from "./copy-default-text";
import type {ColorSpec} from "@msheet/core/colors";
import {PackedCellCodec} from "../internal/packed-cell-codec";
import {isPasteSpecialRange, preparePasteSpecialSourceGeometry} from "./paste-special-geometry";
import {ErrorType} from "@msheet/core/errors";
import type {CellRange} from "@msheet/core/types";
import {CellEditor, readStoredCell, storedCellsInRange, type CellStore} from "../internal/cell-store";
import {equalData} from "../internal/equal-data";
import {ownData, type Immutable} from "../internal/owned-data";
import type {CalculationBudget} from "../model/calculation-limits";
import type {AuthoredCell} from "../model/workbook";
import type {StoredValue} from "../model/value";
import type {CapturedRangeCopySource} from "../range-copy-source";
import {copyCellContent} from "./copy-cell-content";

export interface PasteSpecialCellOptions {
  readonly mode: "values" | "formula" | "formats";
  readonly operation: "none" | "add" | "subtract" | "multiply" | "divide";
  readonly skipBlanks: boolean;
  readonly transpose: boolean;
}

function arithmetic(left: Immutable<StoredValue>, right: Immutable<StoredValue>, operation: Exclude<PasteSpecialCellOptions["operation"], "none">): Immutable<StoredValue> {
  const operand = (value: Immutable<StoredValue>) => value === null ? {kind: "number" as const, value: 0}
    : typeof value === "object" ? value : {kind: "error" as const, type: ErrorType.VALUE};
  const a = operand(left), b = operand(right);
  if (a.kind === "error") return a;
  if (b.kind === "error") return b;
  if (operation === "divide" && b.value === 0) return {kind: "error", type: ErrorType.DIV0};
  const value = operation === "add" ? a.value + b.value : operation === "subtract" ? a.value - b.value
    : operation === "multiply" ? a.value * b.value : a.value / b.value;
  return Number.isFinite(value) ? {kind: "number", value: Object.is(value, -0) ? 0 : value} : {kind: "error", type: ErrorType.NUM};
}

/** Cell participant only: the command coordinator must still validate ownership,
 * protection, rules and borders, then settle the returned provisional changes.
 * Destination reads always refer to the original version, including arithmetic. */
export function preparePasteSpecialCells(input: {
  readonly sources: readonly CapturedRangeCopySource[];
  readonly destination: CellStore<AuthoredCell>;
  readonly wholeAxis?: {readonly bounds: Immutable<RectBounds>; readonly blankBounds: Immutable<RectBounds>; readonly blankTarget: Immutable<RectBounds>};
  /** Original axes for run freezing when the transfer replaces whole axes. */
  readonly oldDestinationAxes?: Omit<CellTransferDestination, "cells">;
  readonly destinationAxes?: Omit<CellTransferDestination, "cells">;
  readonly defaultTextColor?: ColorSpec;
  readonly target: Immutable<CellRange>;
  readonly options: PasteSpecialCellOptions;
  readonly readDestinationValue: (row: number, col: number) => Immutable<StoredValue>;
}, budget: CalculationBudget) {
  const {sources, target, options} = input;
  if (!sources.length || sources.length > 1024) throw new TypeError("Paste Special requires captured source regions.");
  if (!["values", "formula", "formats"].includes(options.mode) || !["none", "add", "subtract", "multiply", "divide"].includes(options.operation)
    || typeof options.skipBlanks !== "boolean" || typeof options.transpose !== "boolean") throw new TypeError("Invalid Paste Special cell options.");
  if (!isPasteSpecialRange(target)) throw new TypeError("Invalid Paste Special destination.");
  const {firstRow, firstCol, lastRow, lastCol} = preparePasteSpecialSourceGeometry(sources, budget);
  for (const source of sources) {
    if ((options.mode === "values" || options.mode === "formula" && options.operation !== "none" || options.skipBlanks) && source.values === undefined)
      throw new TypeError("Paste Special requires copy-time source values.");
  }
  const sourceRows = lastRow - firstRow + 1, sourceCols = lastCol - firstCol + 1;
  const tileRows = options.transpose ? sourceCols : sourceRows, tileCols = options.transpose ? sourceRows : sourceCols;
  const targetRows = target.end.row - target.start.row + 1, targetCols = target.end.col - target.start.col + 1;
  if (targetRows % tileRows || targetCols % tileCols) throw new TypeError("Paste Special destination must contain complete source tiles.");
  const formulaLinksBySource = new Map(sources.map(source => {
    const positions = source.colorContext?.formulaHyperlinkCells ?? [];
    budget.charge("maxMaterializedCells", positions.length);
    return [source, new Set(positions.map(cell => `${cell.row}:${cell.col}`))] as const;
  }));
  const editor = new CellEditor<AuthoredCell>(input.destination, new PackedCellCodec<AuthoredCell>());
  const affected: {row: number; col: number}[] = [];
  let hasFormatTargets = false;
  const installFormat = (source: CapturedRangeCopySource, formatSource: ReturnType<typeof capturedFormatSource>, row: number, col: number, to: {row: number; col: number}) => {
    budget.charge("maxCellReads", 2);
    const entry = readStoredCell(source.sheet.cells, row, col), cell = entry.present ? entry.value : undefined;
    const captured = source.values === undefined ? undefined : readStoredCell(source.values, row, col);
    if (options.skipBlanks && (!cell || cell.content.kind === "literal" && cell.content.input === "") && (!captured?.present || captured.value === null)) return;
    hasFormatTargets = true;
    const previous = readStoredCell(input.destination, to.row, to.col), old = previous.present ? previous.value : undefined;
    const {format: _format, ...rest} = old ?? {content: literal(null)};
    const transferred = createCellTransferRecord({operation: "copy", source: cell, destination: old, content: rest.content,
      sourceBase: copyDefaultText(promoteFirstRunFont(cell?.content, readAuthoredFormat(formatSource, row, col)), source.colorContext?.defaultTextColor, input.defaultTextColor, !!cell?.hyperlink || formulaLinksBySource.get(source)!.has(`${row}:${col}`)),
      destinationAxisBase: axisBaseAt({cells: input.destination, ...input.destinationAxes}, to.row, to.col),
      destinationBase: readAuthoredFormat({cells: input.destination, ...input.destinationAxes}, to.row, to.col, previous), destinationProtection: input.destinationAxes?.protection});
    const oldFormat = readAuthoredFormat({cells: input.destination, ...(input.oldDestinationAxes ?? input.destinationAxes)}, to.row, to.col, previous);
    const newFormat = transferred.format ?? axisBaseAt({cells: input.destination, ...input.destinationAxes}, to.row, to.col);
    const content = freezeRunFonts(rest.content, oldFormat, newFormat, input.defaultTextColor, !!old?.hyperlink);
    const next = ownData({...rest, content, ...(transferred.format === undefined ? {} : {format: transferred.format})});
    budget.charge("maxMaterializedCells", 2); affected.push(to);
    if (next.content.kind === "literal" && next.content.value === null && next.content.input === "" && next.content.source === undefined && Object.keys(next).length === 1) editor.delete(to.row, to.col);
    else if (!previous.present || !equalData(previous.value, next)) editor.set(to.row, to.col, next);
  };
  for (let tileRow = target.start.row; tileRow <= target.end.row; tileRow += tileRows) {
    for (let tileCol = target.start.col; tileCol <= target.end.col; tileCol += tileCols) {
      budget.charge("maxExpressionSteps", 1);
      for (const source of sources) {
        const formatSource = capturedFormatSource(source);
        if (options.mode === "formats") {
          const from = source.range, to = (row: number, col: number) => ({row: tileRow + (options.transpose ? col - firstCol : row - firstRow),
            col: tileCol + (options.transpose ? row - firstRow : col - firstCol)});
          const targetBounds = {topLeft: to(from.start.row, from.start.col), bottomRight: to(from.end.row, from.end.col)};
          const visited = new Set<string>();
          const apply = (row: number, col: number) => {
            const key = `${row}:${col}`;
            if (visited.has(key)) return;
            budget.charge("maxMaterializedCells", 1); visited.add(key);
            installFormat(source, formatSource, row, col, to(row, col));
          };
          const visit = () => budget.charge("maxCellReads", 1);
          for (const store of [source.sheet.cells, source.values ?? null])
            for (const [row, col] of storedCellsInRange<AuthoredCell | StoredValue>(store, from.start.row, from.start.col, from.end.row, from.end.col, visit)) apply(row, col);
          for (const [row, col] of storedCellsInRange(input.destination, targetBounds.topLeft.row, targetBounds.topLeft.col, targetBounds.bottomRight.row, targetBounds.bottomRight.col, visit))
            apply(from.start.row + (options.transpose ? col - targetBounds.topLeft.col : row - targetBounds.topLeft.row),
              from.start.col + (options.transpose ? row - targetBounds.topLeft.row : col - targetBounds.topLeft.col));
          if (!options.skipBlanks) {
            hasFormatTargets = true;
            for (const at of planBlankTransferFormats(formatSource, {cells: input.destination, ...input.destinationAxes},
              input.wholeAxis?.blankBounds ?? {topLeft: from.start, bottomRight: from.end}, input.wholeAxis?.blankTarget ?? targetBounds, budget,
              format => copyDefaultText(format, source.colorContext?.defaultTextColor, input.defaultTextColor), options.transpose)) {
              apply(from.start.row + (options.transpose ? at.col - targetBounds.topLeft.col : at.row - targetBounds.topLeft.row),
                from.start.col + (options.transpose ? at.row - targetBounds.topLeft.row : at.col - targetBounds.topLeft.col));
            }
          }
          continue;
        }
        function* contentCoordinates() {
          if (!input.wholeAxis) {
            for (let row = source.range.start.row; row <= source.range.end.row; row++)
              for (let col = source.range.start.col; col <= source.range.end.col; col++) yield {row, col};
            return;
          }
          const visited = new Set<string>(), bounds = input.wholeAxis.bounds;
          for (const [store, destination] of [[source.sheet.cells, false], [source.values ?? null, false], [input.destination, true]] as const) {
            for (const [r, c] of storedCellsInRange<AuthoredCell | StoredValue>(store,
              destination ? tileRow : bounds.topLeft.row, destination ? tileCol : bounds.topLeft.col,
              destination ? tileRow + bounds.bottomRight.row - bounds.topLeft.row : bounds.bottomRight.row,
              destination ? tileCol + bounds.bottomRight.col - bounds.topLeft.col : bounds.bottomRight.col,
              () => budget.charge("maxCellReads", 1))) {
              const row = destination ? bounds.topLeft.row + r - tileRow : r;
              const col = destination ? bounds.topLeft.col + c - tileCol : c;
              const key = `${row}:${col}`;
              if (visited.has(key)) continue;
              budget.charge("maxMaterializedCells", 1); visited.add(key); yield {row, col};
            }
          }
        }
        for (const {row, col} of contentCoordinates()) {
          budget.charge("maxCellReads", 2);
          const entry = readStoredCell<AuthoredCell>(source.sheet.cells, row, col), cell = entry.present ? entry.value : undefined;
          const captured = source.values === undefined ? undefined : readStoredCell<StoredValue>(source.values, row, col);
          const value = captured?.present ? captured.value : null;
          const blank = (!cell || cell.content.kind === "literal" && cell.content.input === "") && value === null;
          if (options.skipBlanks && blank) continue;
          const to = {row: tileRow + (options.transpose ? col - firstCol : row - firstRow),
            col: tileCol + (options.transpose ? row - firstRow : col - firstCol)};
          budget.charge("maxCellReads", 1); budget.charge("maxMaterializedCells", 2);
          affected.push(to);
          const previous = readStoredCell(input.destination, to.row, to.col), old = previous.present ? previous.value : undefined;
          const content = options.operation !== "none" ? literal(arithmetic(input.readDestinationValue(to.row, to.col), value, options.operation))
              : options.mode === "values" ? cell?.content.kind === "literal" && equalData(cell.content.value, value)
                && (cell.content.source?.kind === "text" || cell.content.source?.kind === "boolean") ? cell.content : literal(value)
              : cell ? copyCellContent(cell.content, {row, col}, to, source.sheet.name, budget) : literal(null);
          const plain = content.kind === "literal" ? (({runs: _runs, ...rest}) => rest)(content) : content;
          const rich = old?.content.kind === "literal" && old.content.runs;
          const unchanged = rich && equalLiteralText(old.content, plain);
          const format = rich && !unchanged ? promoteAndSettle(old.content,
            readAuthoredFormat({cells: input.destination, ...input.destinationAxes}, to.row, to.col, previous),
            axisBaseAt({cells: input.destination, ...input.destinationAxes}, to.row, to.col)).settled : old?.format;
          const next = ownData({...old, content: unchanged ? old.content : plain, ...(format === undefined ? {} : {format})});
          if (next.content.kind === "literal" && next.content.value === null && next.content.input === "" && next.content.source === undefined
            && Object.keys(next).length === 1) editor.delete(to.row, to.col);
          else if (!previous.present || !equalData(previous.value, next)) editor.set(to.row, to.col, next);
        }
      }
    }
  }
  return {...editor.finish(), affected: ownData(affected), hasFormatTargets};
}
