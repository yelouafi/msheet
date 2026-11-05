import {MAX_ROWS, MAX_COLS, isCellCoordinate, labelToCoord} from "@msheet/core/cell-address";
import type { ASTNode } from "./ast";
import type { EvalContext } from "./eval-context";
import type { CellValue, NamedRange, Worksheet } from "@msheet/core/types";
import { SpreadsheetError, ErrorType, isError } from "@msheet/core/errors";
import { coerceToLogical } from "./coercion";
import { getCountArg } from "./function-groups/shared";
import { parse } from "./parser";
import {
  createArrayValue,
  createReferenceValue, createDeferredReferenceValue,
  isArrayValue,
  isArrayLikeValue,
  isReferenceValue,
  toArrayLikeResult,
  type FormulaResult,
  type FormulaReferenceValue,
} from "./reference-value";
import { tokenize } from "./tokenizer";

export type ReferenceData = FormulaReferenceValue;
export type ArrayLikeData = ReturnType<typeof toArrayLikeResult>;
export type ArrayLikeResultData = FormulaReferenceValue | ReturnType<typeof createArrayValue>;

type ArrayLikeProjectionSource = ArrayLikeData | ArrayLikeResultData;

export const EXCEL_MAX_COL_INDEX = MAX_COLS - 1; // XFD
export const EXCEL_MAX_ROW_INDEX = MAX_ROWS - 1; // 1,048,576 rows

export function resolveReferenceData(
  arg: ASTNode,
  ctx: EvalContext,
): ReferenceData | SpreadsheetError {
  if (arg.type === "cellRef") {
    if (!isCellCoordinate(arg.ref.row, arg.ref.col)) return new SpreadsheetError(ErrorType.REF);
    const sheet = arg.ref.sheet ?? ctx.currentSheet;
    return createReferenceValue({
      sheet,
      startRow: arg.ref.row,
      startCol: arg.ref.col,
      height: 1,
      width: 1,
      values: ctx.getRangeValues(
        sheet,
        arg.ref.row,
        arg.ref.col,
        arg.ref.row,
        arg.ref.col,
      ),
    });
  }

  if (arg.type === "range") {
    if (!isCellCoordinate(arg.start.row, arg.start.col) || !isCellCoordinate(arg.end.row, arg.end.col)) return new SpreadsheetError(ErrorType.REF);
    const sheet = arg.start.sheet ?? ctx.currentSheet;
    const startRow = Math.min(arg.start.row, arg.end.row);
    const endRow = Math.max(arg.start.row, arg.end.row);
    const startCol = Math.min(arg.start.col, arg.end.col);
    const endCol = Math.max(arg.start.col, arg.end.col);
    return createReferenceValue({
      sheet,
      startRow,
      startCol,
      height: (endRow - startRow) + 1,
      width: (endCol - startCol) + 1,
      values: ctx.getRangeValues(sheet, startRow, startCol, endRow, endCol),
    });
  }

  return new SpreadsheetError(ErrorType.VALUE);
}

export function resolveNamedRangeFormulaResult(
  namedRange: NamedRange | undefined,
  sheets: Record<string, Worksheet>,
  getRangeValues: (
    sheet: string,
    startRow: number,
    startCol: number,
    endRow: number,
    endCol: number,
  ) => CellValue[][],
  referenceIntent = false,
): FormulaResult | undefined {
  if (!namedRange) return undefined;
  if (namedRange.referenceError) return new SpreadsheetError(ErrorType.REF);

  const sheet = sheets[namedRange.sheetId];
  if (!sheet) return new SpreadsheetError(ErrorType.REF);

  const { start, end } = namedRange;
  if (!isCellCoordinate(start.row, start.col) || !isCellCoordinate(end.row, end.col)) return new SpreadsheetError(ErrorType.REF);
  const bounds = {sheet: sheet.name, startRow: start.row, startCol: start.col,
    height: end.row - start.row + 1, width: end.col - start.col + 1};
  return referenceIntent ? createDeferredReferenceValue(bounds, target => getRangeValues(target.sheet, target.startRow, target.startCol,
    target.startRow + target.height - 1, target.startCol + target.width - 1))
    : createReferenceValue({...bounds, values: getRangeValues(sheet.name, start.row, start.col, end.row, end.col)});
}

export function resolveReferenceOperand(
  arg: ASTNode,
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): ReferenceData | SpreadsheetError {
  const ref = resolveReferenceData(arg, ctx);
  if (!isError(ref)) return ref;
  if (arg.type === "cellRef" || arg.type === "range") return ref;

  const value = evaluate(arg, ctx);
  return isError(value) || isReferenceValue(value) ? value : new SpreadsheetError(ErrorType.VALUE);
}

export function resolveArrayLikeOperand(
  arg: ASTNode,
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): ArrayLikeData | SpreadsheetError {
  const ref = resolveReferenceData(arg, ctx);
  if (!isError(ref)) return toArrayLikeResult(ref);
  if (arg.type === "cellRef" || arg.type === "range") return ref;

  const value = evaluate(arg, ctx);
  return isError(value) ? value : isArrayLikeValue(value)
    ? toArrayLikeResult(value)
    : new SpreadsheetError(ErrorType.VALUE);
}

export function resolveArrayLikeResultOperand(
  arg: ASTNode,
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): ArrayLikeResultData | SpreadsheetError {
  const ref = resolveReferenceData(arg, ctx);
  if (!isError(ref)) return ref;
  if (arg.type === "cellRef" || arg.type === "range") return ref;

  const value = evaluate(arg, ctx);
  return isError(value) || isReferenceValue(value) || isArrayValue(value)
    ? value
    : new SpreadsheetError(ErrorType.VALUE);
}

export function getCurrentCellIndex(
  ctx: EvalContext,
  axis: "row" | "col",
): number | SpreadsheetError {
  const currentCell = ctx.currentCell;
  if (!currentCell) return new SpreadsheetError(ErrorType.VALUE);
  return axis === "row" ? currentCell.row : currentCell.col;
}

export function getPositiveIndexArg(
  arg: ASTNode | undefined,
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): number | SpreadsheetError | null {
  if (!arg || arg.type === "omitted") return null;
  const index = getCountArg(evaluate(arg, ctx), ctx);
  if (isError(index)) return index;
  if (index < 0) return new SpreadsheetError(ErrorType.REF);
  return index;
}

export function getCountValueArg(
  arg: ASTNode | undefined,
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): number | SpreadsheetError | null {
  if (!arg || arg.type === "omitted") return null;
  return getCountArg(evaluate(arg, ctx), ctx);
}

export function getPositiveCountValueArg(
  arg: ASTNode | undefined,
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): number | SpreadsheetError | null {
  if (!arg || arg.type === "omitted") return null;
  const count = getCountArg(evaluate(arg, ctx), ctx);
  if (isError(count)) return count;
  if (count < 1) return new SpreadsheetError(ErrorType.VALUE);
  return count;
}

export function getLogicalValueArg(
  arg: ASTNode | undefined,
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
  fallback: boolean,
): boolean | SpreadsheetError {
  if (!arg || arg.type === "omitted") return fallback;
  const value = evaluate(arg, ctx);
  if (isError(value)) return value;
  return coerceToLogical(value);
}

function sliceReferenceData(
  ref: ReferenceData,
  rowIndex: number,
  colIndex: number,
  height: number,
  width: number,
): ReferenceData | SpreadsheetError {
  if (rowIndex < 1 || colIndex < 1) {
    return new SpreadsheetError(ErrorType.VALUE);
  }
  if ((rowIndex + height - 1) > ref.height || (colIndex + width - 1) > ref.width) {
    return new SpreadsheetError(ErrorType.REF);
  }

  return createReferenceValue({
    sheet: ref.sheet,
    startRow: ref.startRow + rowIndex - 1,
    startCol: ref.startCol + colIndex - 1,
    height,
    width,
    values: ref.values
      .slice(rowIndex - 1, rowIndex - 1 + height)
      .map((row) => row.slice(colIndex - 1, colIndex - 1 + width)),
  });
}

function createSelectionIndexes(start: number, count: number): number[] {
  return Array.from({ length: count }, (_, index) => start + index);
}

function areSequentialIndexes(indexes: readonly number[]): boolean {
  if (indexes.length <= 1) return true;
  for (let index = 1; index < indexes.length; index += 1) {
    if (indexes[index] !== (indexes[0] ?? 0) + index) {
      return false;
    }
  }
  return true;
}

function projectArrayLikeValue(
  source: ArrayLikeProjectionSource,
  rowIndexes: readonly number[],
  colIndexes: readonly number[],
  options: {
    preserveReference?: boolean;
  } = {},
): FormulaResult {
  if (
    options.preserveReference
    && isReferenceValue(source)
    && areSequentialIndexes(rowIndexes)
    && areSequentialIndexes(colIndexes)
  ) {
    return sliceReferenceData(
      source,
      (rowIndexes[0] ?? 0) + 1,
      (colIndexes[0] ?? 0) + 1,
      rowIndexes.length,
      colIndexes.length,
    );
  }

  return createArrayValue({
    height: rowIndexes.length,
    width: colIndexes.length,
    values: rowIndexes.map((rowIndex) => {
      const row = source.values[rowIndex] ?? [];
      return colIndexes.map((colIndex) => row[colIndex] ?? null);
    }),
  });
}

export function sliceArrayLikeValue(
  source: ArrayLikeResultData,
  rowIndex: number,
  colIndex: number,
  height: number,
  width: number,
): FormulaResult | SpreadsheetError {
  if (isReferenceValue(source)) {
    return sliceReferenceData(source, rowIndex, colIndex, height, width);
  }

  if (rowIndex < 1 || colIndex < 1) {
    return new SpreadsheetError(ErrorType.VALUE);
  }
  if ((rowIndex + height - 1) > source.height || (colIndex + width - 1) > source.width) {
    return new SpreadsheetError(ErrorType.REF);
  }

  return projectArrayLikeValue(
    source,
    createSelectionIndexes(rowIndex - 1, height),
    createSelectionIndexes(colIndex - 1, width),
    { preserveReference: true },
  );
}

export function resolveIndirectReference(
  text: string,
  ctx: EvalContext,
  a1Style: boolean,
): FormulaReferenceValue | SpreadsheetError {
  if (!a1Style) {
    return resolveR1C1IndirectReference(text, ctx);
  }

  let parsed: ASTNode;
  try {
    parsed = parse(tokenize(text.trim()));
  } catch {
    return new SpreadsheetError(ErrorType.REF);
  }

  if (parsed.type !== "cellRef" && parsed.type !== "range") {
    return new SpreadsheetError(ErrorType.REF);
  }

  const reference = resolveReferenceData(parsed, ctx);
  return isError(reference)
    ? new SpreadsheetError(ErrorType.REF)
    : reference;
}

function splitIndirectSheetReference(
  text: string,
): { sheet: string | undefined; body: string } {
  let bangIndex = -1;
  let inQuote = false;

  for (let index = 0; index < text.length; index += 1) {
    const char = text[index];
    if (char === "'") {
      if (inQuote && text[index + 1] === "'") {
        index += 1;
        continue;
      }
      inQuote = !inQuote;
      continue;
    }
    if (char === "!" && !inQuote) {
      bangIndex = index;
    }
  }

  if (bangIndex < 0) {
    return { sheet: undefined, body: text };
  }

  const rawSheet = text.slice(0, bangIndex).trim();
  const body = text.slice(bangIndex + 1).trim();
  const quotedSheet = rawSheet.match(/^'(.*)'$/)?.[1];
  return {
    sheet: quotedSheet ? quotedSheet.replace(/''/g, "'") : rawSheet,
    body,
  };
}

function parseR1C1Axis(
  token: string,
  axis: "R" | "C",
  currentIndex: number,
  maxIndex: number,
): { index: number; abs: boolean } | SpreadsheetError | null {
  const match = token.match(new RegExp(`^${axis}(?:\\[(-?\\d+)\\]|(\\d+))?$`, "i"));
  if (!match) return null;

  const [, relativeText, absoluteText] = match;
  const index = relativeText !== undefined
    ? currentIndex + Number(relativeText)
    : absoluteText !== undefined
      ? Number(absoluteText) - 1
      : currentIndex;
  const abs = absoluteText !== undefined;

  if (!Number.isInteger(index) || index < 0 || index > maxIndex) {
    return new SpreadsheetError(ErrorType.REF);
  }

  return { index, abs };
}

function parseR1C1CellNode(
  token: string,
  ctx: EvalContext,
  sheet: string | undefined,
): ASTNode | SpreadsheetError {
  const match = token.match(/^(R(?:\[-?\d+\]|\d+)?)?(C(?:\[-?\d+\]|\d+)?)?$/i);
  if (!match || !match[1] || !match[2]) {
    return new SpreadsheetError(ErrorType.REF);
  }

  const currentCell = ctx.currentCell;
  if (!currentCell) return new SpreadsheetError(ErrorType.REF);

  const row = parseR1C1Axis(match[1], "R", currentCell.row, EXCEL_MAX_ROW_INDEX);
  if (row === null || isError(row)) {
    return row ?? new SpreadsheetError(ErrorType.REF);
  }
  const col = parseR1C1Axis(match[2], "C", currentCell.col, EXCEL_MAX_COL_INDEX);
  if (col === null || isError(col)) {
    return col ?? new SpreadsheetError(ErrorType.REF);
  }

  return {
    type: "cellRef",
    ref: {
      row: row.index,
      col: col.index,
      absRow: row.abs,
      absCol: col.abs,
      sheet,
    },
    span: { start: 0, end: token.length },
  };
}

function resolveR1C1IndirectReference(
  text: string,
  ctx: EvalContext,
): FormulaReferenceValue | SpreadsheetError {
  const { sheet, body } = splitIndirectSheetReference(text.trim());
  if (body === "") return new SpreadsheetError(ErrorType.REF);

  const rangeParts = body.split(":");
  if (rangeParts.length < 1 || rangeParts.length > 2) {
    return new SpreadsheetError(ErrorType.REF);
  }

  const start = parseR1C1CellNode(rangeParts[0], ctx, sheet);
  if (isError(start) || start.type !== "cellRef") {
    return isError(start) ? start : new SpreadsheetError(ErrorType.REF);
  }

  const parsed = rangeParts.length === 2
    ? (() => {
        const end = parseR1C1CellNode(rangeParts[1], ctx, sheet);
        if (isError(end) || end.type !== "cellRef") {
          return isError(end) ? end : new SpreadsheetError(ErrorType.REF);
        }
        return {
          type: "range" as const,
          start: start.ref,
          end: end.ref,
          span: { start: 0, end: body.length },
        };
      })()
    : start;

  if (isError(parsed)) return parsed;

  const reference = resolveReferenceData(parsed, ctx);
  return isError(reference)
    ? new SpreadsheetError(ErrorType.REF)
    : reference;
}

function columnNumberToLetter(colNum: number): string {
  let result = "";
  let n = colNum;
  while (n > 0) {
    const rem = (n - 1) % 26;
    result = String.fromCharCode(65 + rem) + result;
    n = Math.floor((n - 1) / 26);
  }
  return result;
}

export function buildAddressResult(
  rowNum: number,
  colNum: number,
  absNum: number,
  a1Style: boolean,
  sheetPrefix: string,
): string {
  if (a1Style) {
    const colLetter = columnNumberToLetter(colNum);
    const rowAbsolute = absNum === 1 || absNum === 2;
    const colAbsolute = absNum === 1 || absNum === 3;
    const colPart = colAbsolute ? `$${colLetter}` : colLetter;
    const rowPart = rowAbsolute ? `$${rowNum}` : String(rowNum);
    return `${sheetPrefix}${colPart}${rowPart}`;
  }

  const rowAbsolute = absNum === 1 || absNum === 2;
  const colAbsolute = absNum === 1 || absNum === 3;
  const rowPart = rowAbsolute ? `R${rowNum}` : `R[${rowNum}]`;
  const colPart = colAbsolute ? `C${colNum}` : `C[${colNum}]`;
  return `${sheetPrefix}${rowPart}${colPart}`;
}

export function getAddressSheetPrefix(sheetName: string): string {
  const cell = labelToCoord(sheetName);
  const isCellReference = (cell !== null && isCellCoordinate(cell.row, cell.col))
    || /^R[0-9]*C[0-9]*$/i.test(sheetName);
  return /^[\p{L}_][\p{L}\p{Nd}_.]*$/u.test(sheetName) && !isCellReference
    ? `${sheetName}!`
    : `'${sheetName.replace(/'/g, "''")}'!`;
}
