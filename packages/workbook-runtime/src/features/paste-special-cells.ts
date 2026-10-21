import {copyDefaultText} from "./copy-default-text";
import type {ColorSpec} from "@msheet/core/colors";
import {PackedCellCodec} from "../internal/packed-cell-codec";
import {pasteFormulaValue} from "./paste-formula-value";
import type {NumericBackend} from "@msheet/core/numeric";
import {isPasteSpecialRange, preparePasteSpecialSourceGeometry} from "./paste-special-geometry";
import {ErrorType} from "@msheet/core/errors";
import type {CellRange} from "@msheet/core/types";
import {CellEditor, readStoredCell, type CellStore} from "../internal/cell-store";
import {equalData} from "../internal/equal-data";
import {ownData, type Immutable} from "../internal/owned-data";
import type {CalculationBudget} from "../model/calculation-limits";
import type {AuthoredCell, CellContent, WorkbookSettings} from "../model/workbook";
import type {StoredValue} from "../model/value";
import type {CapturedRangeCopySource} from "../range-copy-source";
import {copyCellContent} from "./copy-cell-content";

export interface PasteSpecialCellOptions {
  readonly mode: "values" | "formula" | "formats";
  readonly operation: "none" | "add" | "subtract" | "multiply" | "divide";
  readonly skipBlanks: boolean;
  readonly transpose: boolean;
}

function literal(value: Immutable<StoredValue>): Immutable<CellContent> {
  const input = value === null ? "" : typeof value === "string" ? value : typeof value === "boolean" ? value ? "TRUE" : "FALSE"
    : value.kind === "number" ? String(value.value) : value.type;
  return ownData({kind: "literal", input, value});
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
  readonly settings?: Immutable<WorkbookSettings>;
  readonly numericBackend?: NumericBackend;
  readonly destination: CellStore<AuthoredCell>;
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
  for (let tileRow = target.start.row; tileRow <= target.end.row; tileRow += tileRows) {
    for (let tileCol = target.start.col; tileCol <= target.end.col; tileCol += tileCols) {
      budget.charge("maxExpressionSteps", 1);
      for (const source of sources) {
        for (let row = source.range.start.row; row <= source.range.end.row; row++) {
          for (let col = source.range.start.col; col <= source.range.end.col; col++) {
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
            let next: Immutable<AuthoredCell>;
            if (options.mode === "formats") {
              const {format: _format, ...rest} = old ?? {content: literal(null)};
              const format = copyDefaultText(cell?.format, source.colorContext?.defaultTextColor, input.defaultTextColor, !!cell?.hyperlink || formulaLinksBySource.get(source)!.has(`${row}:${col}`));
              next = ownData({...rest, ...(format === undefined ? {} : {format})});
            } else {
              const content = options.operation !== "none" ? literal(arithmetic(input.readDestinationValue(to.row, to.col), value, options.operation))
                : options.mode === "values" ? cell?.content.kind === "formula" ? pasteFormulaValue(cell, value, input.settings ?? {}, budget, input.numericBackend)
                  : cell?.content.kind === "literal" && equalData(cell.content.value, value) ? cell.content : literal(value)
                : cell ? copyCellContent(cell.content, {row, col}, to, source.sheet.name, budget) : literal(null);
              next = ownData({...old, content});
            }
            if (next.content.kind === "literal" && next.content.value === null && next.content.input === "" && next.content.source === undefined
              && Object.keys(next).length === 1) editor.delete(to.row, to.col);
            else if (!previous.present || !equalData(previous.value, next)) editor.set(to.row, to.col, next);
          }
        }
      }
    }
  }
  return {...editor.finish(), affected: ownData(affected)};
}
