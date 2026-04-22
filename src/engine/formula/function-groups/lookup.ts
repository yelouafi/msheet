import type { ASTNode } from "../ast";
import type { CellValue } from "../../core/types";
import type { FormulaFunctionDefinition } from "../function-definition";
import type { EvalContext } from "../evaluator";
import { SpreadsheetError, ErrorType, isError } from "../../core/errors";
import { isNumericValue, numberBackend, type NumericValue } from "../../numeric";
import { coerceToNumeric, isTruthyCellValue, isTruthyValue } from "../coercion";
import {
  defineCollectedVectorizedFormulaFunction,
  defineVectorizedFormulaFunction,
  liftFormulaResults,
} from "../function-runner";
import { parse } from "../parser";
import { tokenize } from "../tokenizer";
import { getCountArg } from "./shared";
import {
  createArrayValue,
  createReferenceValue,
  getArrayLikeScalarValue,
  isArrayLikeValue,
  isReferenceValue,
  toArrayLikeResult,
  type FormulaResult,
  type FormulaReferenceValue,
} from "../reference-value";
import {
  createLambdaInvoker,
  extractLambdaDefinition,
  invokeLambda,
  type FormulaLambdaDefinition,
} from "../lambda";

type ReferenceData = FormulaReferenceValue;
type ArrayLikeData = ReturnType<typeof toArrayLikeResult>;
type ArrayLikeResultData = FormulaReferenceValue | ReturnType<typeof createArrayValue>;
type ArrayLikeProjectionSource = ArrayLikeData | ArrayLikeResultData;
type LookupTableState = { table: ArrayLikeData; vector: CellValue[] };

type MatchMode = -1 | 0 | 1;
type XMatchMode = -1 | 0 | 1 | 2;
type SearchMode = -2 | -1 | 1 | 2;
type SortOrder = -1 | 1;
type SortAxis = "row" | "col";
type PreparedSortValue = {
  rank: number;
  isBlank: boolean;
  hasNumber: boolean;
  numberValue: number;
  isBoolean: boolean;
  booleanValue: boolean;
  isError: boolean;
  errorType: ErrorType | null;
  textValue: string;
};
type FlattenIgnoreMode = 0 | 1 | 2 | 3;
type LookupSearchSpec =
  | { kind: "match"; mode: MatchMode }
  | { kind: "xmatch"; matchMode: XMatchMode; searchMode: SearchMode };

const EXCEL_MAX_COL_INDEX = 16383; // XFD
const EXCEL_MAX_ROW_INDEX = 1048575; // 1,048,576 rows

function resolveReferenceData(
  arg: ASTNode,
  ctx: EvalContext,
): ReferenceData | SpreadsheetError {
  if (arg.type === "cellRef") {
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

function resolveReferenceOperand(
  arg: ASTNode,
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): ReferenceData | SpreadsheetError {
  const ref = resolveReferenceData(arg, ctx);
  if (!isError(ref)) return ref;

  const value = evaluate(arg, ctx);
  return isReferenceValue(value) ? value : new SpreadsheetError(ErrorType.VALUE);
}

function resolveArrayLikeOperand(
  arg: ASTNode,
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): ArrayLikeData | SpreadsheetError {
  const ref = resolveReferenceData(arg, ctx);
  if (!isError(ref)) return toArrayLikeResult(ref);

  const value = evaluate(arg, ctx);
  return isArrayLikeValue(value)
    ? toArrayLikeResult(value)
    : new SpreadsheetError(ErrorType.VALUE);
}

function resolveStackOperand(
  arg: ASTNode,
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): ArrayLikeData | SpreadsheetError {
  const ref = resolveReferenceData(arg, ctx);
  if (!isError(ref)) return toArrayLikeResult(ref);

  const value = evaluate(arg, ctx);
  if (isError(value)) return value;
  if (isArrayLikeValue(value)) return toArrayLikeResult(value);

  return {
    height: 1,
    width: 1,
    values: [[value]],
  };
}

function resolveArrayLikeResultOperand(
  arg: ASTNode,
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): FormulaReferenceValue | ReturnType<typeof createArrayValue> | SpreadsheetError {
  const ref = resolveReferenceData(arg, ctx);
  if (!isError(ref)) return ref;

  const value = evaluate(arg, ctx);
  return isArrayLikeValue(value)
    ? value
    : new SpreadsheetError(ErrorType.VALUE);
}

function resolveFilterIncludeOperand(
  arg: ASTNode,
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): ArrayLikeData | SpreadsheetError {
  const ref = resolveReferenceData(arg, ctx);
  if (!isError(ref)) return toArrayLikeResult(ref);

  const value = evaluate(arg, ctx);
  if (isError(value)) return value;
  if (isArrayLikeValue(value)) return toArrayLikeResult(value);

  return {
    height: 1,
    width: 1,
    values: [[value]],
  };
}

function getCurrentCellIndex(
  ctx: EvalContext,
  axis: "row" | "col",
): number | SpreadsheetError {
  const currentCell = ctx.currentCell;
  if (!currentCell) return new SpreadsheetError(ErrorType.VALUE);
  return axis === "row" ? currentCell.row : currentCell.col;
}

function getLookupVector(
  ref: ArrayLikeData,
): CellValue[] | SpreadsheetError {
  if (ref.height === 1) return ref.values[0] ?? [];
  if (ref.width === 1) return ref.values.map((row) => row[0] ?? null);
  return new SpreadsheetError(ErrorType.VALUE);
}

function getLookupVectorInfo(
  ref: ArrayLikeData,
): { values: CellValue[]; lookupAxis: "row" | "col" } | SpreadsheetError {
  if (ref.height === 1) {
    return {
      values: ref.values[0] ?? [],
      lookupAxis: "col",
    };
  }
  if (ref.width === 1) {
    return {
      values: ref.values.map((row) => row[0] ?? null),
      lookupAxis: "row",
    };
  }
  return new SpreadsheetError(ErrorType.VALUE);
}

function getLookupVectorOperand(
  arg: ASTNode,
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): CellValue[] | SpreadsheetError {
  const ref = resolveArrayLikeOperand(arg, ctx, evaluate);
  if (isError(ref)) return ref;
  return getLookupVector(ref);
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

function sliceArrayLikeValue(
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

function resolveXLookupReturnValue(
  returnArray: FormulaReferenceValue | ReturnType<typeof createArrayValue>,
  lookupAxis: "row" | "col",
  lookupLength: number,
  matchIndex: number,
): FormulaResult | SpreadsheetError {
  if (lookupAxis === "row") {
    if (returnArray.height !== lookupLength) {
      return new SpreadsheetError(ErrorType.VALUE);
    }
    return sliceArrayLikeValue(returnArray, matchIndex + 1, 1, 1, returnArray.width);
  }

  if (returnArray.width !== lookupLength) {
    return new SpreadsheetError(ErrorType.VALUE);
  }
  return sliceArrayLikeValue(returnArray, 1, matchIndex + 1, returnArray.height, 1);
}

function getPositiveIndexArg(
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

function getCountValueArg(
  arg: ASTNode | undefined,
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): number | SpreadsheetError | null {
  if (!arg || arg.type === "omitted") return null;
  return getCountArg(evaluate(arg, ctx), ctx);
}

function getPositiveCountValueArg(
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

function getNumericValueArg(
  arg: ASTNode | undefined,
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): NumericValue | SpreadsheetError | null {
  if (!arg || arg.type === "omitted") return null;
  return coerceToNumeric(evaluate(arg, ctx), ctx.numeric);
}

function isMissingArg(arg: ASTNode | undefined): boolean {
  return !arg || arg.type === "omitted";
}

function getScalarMatchMode(
  value: CellValue,
  ctx: EvalContext,
): MatchMode | SpreadsheetError {
  const raw = getCountArg(value, ctx);
  if (isError(raw)) return raw;
  if (raw === -1 || raw === 0 || raw === 1) return raw;
  return new SpreadsheetError(ErrorType.VALUE);
}

function getXMatchMode(
  arg: ASTNode | undefined,
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): XMatchMode | SpreadsheetError {
  if (isMissingArg(arg)) return 0;
  const raw = getCountArg(evaluate(arg!, ctx), ctx);
  if (isError(raw)) return raw;
  if (raw === -1 || raw === 0 || raw === 1 || raw === 2) return raw;
  return new SpreadsheetError(ErrorType.VALUE);
}

function getScalarXMatchMode(
  value: CellValue,
  ctx: EvalContext,
): XMatchMode | SpreadsheetError {
  const raw = getCountArg(value, ctx);
  if (isError(raw)) return raw;
  if (raw === -1 || raw === 0 || raw === 1 || raw === 2) return raw;
  return new SpreadsheetError(ErrorType.VALUE);
}

function getSearchMode(
  arg: ASTNode | undefined,
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): SearchMode | SpreadsheetError {
  if (isMissingArg(arg)) return 1;
  const raw = getCountArg(evaluate(arg!, ctx), ctx);
  if (isError(raw)) return raw;
  if (raw === -2 || raw === -1 || raw === 1 || raw === 2) return raw;
  return new SpreadsheetError(ErrorType.VALUE);
}

function getScalarSearchMode(
  value: CellValue,
  ctx: EvalContext,
): SearchMode | SpreadsheetError {
  const raw = getCountArg(value, ctx);
  if (isError(raw)) return raw;
  if (raw === -2 || raw === -1 || raw === 1 || raw === 2) return raw;
  return new SpreadsheetError(ErrorType.VALUE);
}

function getSortIndexArg(
  arg: ASTNode | undefined,
  size: number,
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): number | SpreadsheetError {
  if (isMissingArg(arg)) return 1;
  const index = getCountArg(evaluate(arg!, ctx), ctx);
  if (isError(index)) return index;
  if (index < 1 || index > size) return new SpreadsheetError(ErrorType.VALUE);
  return index;
}

function getSortOrderArg(
  arg: ASTNode | undefined,
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): SortOrder | SpreadsheetError {
  if (isMissingArg(arg)) return 1;
  const order = getCountArg(evaluate(arg!, ctx), ctx);
  if (isError(order)) return order;
  if (order === -1 || order === 1) return order;
  return new SpreadsheetError(ErrorType.VALUE);
}

function getLogicalValueArg(
  arg: ASTNode | undefined,
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
  fallback: boolean,
): boolean | SpreadsheetError {
  if (!arg || arg.type === "omitted") return fallback;
  const value = evaluate(arg, ctx);
  if (isError(value)) return value;
  return isTruthyValue(value, ctx.numeric);
}

function getFlattenIgnoreArg(
  arg: ASTNode | undefined,
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): FlattenIgnoreMode | SpreadsheetError {
  if (!arg || arg.type === "omitted") return 0;
  const ignoreMode = getCountArg(evaluate(arg, ctx), ctx);
  if (isError(ignoreMode)) return ignoreMode;
  if (ignoreMode === 0 || ignoreMode === 1 || ignoreMode === 2 || ignoreMode === 3) {
    return ignoreMode;
  }
  return new SpreadsheetError(ErrorType.VALUE);
}

function getTrimModeArg(
  arg: ASTNode | undefined,
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): 0 | 1 | 2 | 3 | SpreadsheetError {
  if (!arg || arg.type === "omitted") return 3;
  const trimMode = getCountArg(evaluate(arg, ctx), ctx);
  if (isError(trimMode)) return trimMode;
  if (trimMode === 0 || trimMode === 1 || trimMode === 2 || trimMode === 3) {
    return trimMode;
  }
  return new SpreadsheetError(ErrorType.VALUE);
}

function getPositiveWrapCountArg(
  arg: ASTNode | undefined,
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): number | SpreadsheetError {
  if (!arg || arg.type === "omitted") return new SpreadsheetError(ErrorType.VALUE);
  const wrapCount = getCountArg(evaluate(arg, ctx), ctx);
  if (isError(wrapCount)) return wrapCount;
  if (wrapCount < 1) return new SpreadsheetError(ErrorType.NUM);
  return wrapCount;
}

function resolveTakeSlice(
  size: number,
  count: number | null,
): { start: number; count: number } | SpreadsheetError {
  if (count === null) {
    return { start: 0, count: size };
  }
  if (count === 0) {
    return new SpreadsheetError(ErrorType.CALC);
  }

  const nextCount = Math.min(Math.abs(count), size);
  return {
    start: count > 0 ? 0 : size - nextCount,
    count: nextCount,
  };
}

function resolveDropSlice(
  size: number,
  count: number | null,
): { start: number; count: number } | SpreadsheetError {
  if (count === null) {
    return { start: 0, count: size };
  }
  if (count === 0) {
    return new SpreadsheetError(ErrorType.CALC);
  }

  const dropCount = Math.min(Math.abs(count), size);
  const remaining = size - dropCount;
  if (remaining === 0) {
    return new SpreadsheetError(ErrorType.CALC);
  }

  return {
    start: count > 0 ? dropCount : 0,
    count: remaining,
  };
}

function normalizeChooseIndex(
  index: number,
  size: number,
): number | SpreadsheetError {
  if (index === 0 || Math.abs(index) > size) {
    return new SpreadsheetError(ErrorType.VALUE);
  }
  return index > 0 ? index - 1 : size + index;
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

function createSlicedArrayValue(
  source: ArrayLikeProjectionSource,
  rowSlice: { start: number; count: number },
  colSlice: { start: number; count: number },
): FormulaResult {
  return projectArrayLikeValue(
    source,
    createSelectionIndexes(rowSlice.start, rowSlice.count),
    createSelectionIndexes(colSlice.start, colSlice.count),
  );
}

function createProjectedArrayValue(
  source: ArrayLikeProjectionSource,
  rowIndexes: readonly number[],
  colIndexes: readonly number[],
  options: {
    preserveReference?: boolean;
  } = {},
): FormulaResult {
  return projectArrayLikeValue(source, rowIndexes, colIndexes, options);
}

function createAxisProjectedArrayValue(
  source: ArrayLikeProjectionSource,
  axis: SortAxis,
  indexes: readonly number[],
  options: {
    preserveReference?: boolean;
  } = {},
): FormulaResult {
  return createProjectedArrayValue(
    source,
    axis === "row" ? indexes : createSequentialIndexes(source.height),
    axis === "col" ? indexes : createSequentialIndexes(source.width),
    options,
  );
}

function createSequenceArrayValue(
  rows: number,
  columns: number,
  start: NumericValue,
  step: NumericValue,
  ctx: EvalContext,
): FormulaResult {
  let nextValue = start;
  const values: CellValue[][] = [];

  for (let rowIndex = 0; rowIndex < rows; rowIndex += 1) {
    const row: CellValue[] = [];
    for (let colIndex = 0; colIndex < columns; colIndex += 1) {
      row.push(nextValue);
      nextValue = ctx.numeric.add(nextValue, step);
    }
    values.push(row);
  }

  return createArrayValue({
    height: rows,
    width: columns,
    values,
  });
}

function createRandomArrayValue(
  rows: number,
  columns: number,
  min: NumericValue,
  max: NumericValue,
  wholeNumber: boolean,
  ctx: EvalContext,
): FormulaResult | SpreadsheetError {
  const minValue = ctx.numeric.toApproxNumber(min);
  const maxValue = ctx.numeric.toApproxNumber(max);
  if (minValue > maxValue) {
    return new SpreadsheetError(ErrorType.VALUE);
  }

  let integerMin = minValue;
  let integerMax = maxValue;
  if (wholeNumber) {
    integerMin = Math.ceil(minValue);
    integerMax = Math.floor(maxValue);
    if (integerMin > integerMax) {
      return new SpreadsheetError(ErrorType.VALUE);
    }
  }

  const values: CellValue[][] = [];
  for (let rowIndex = 0; rowIndex < rows; rowIndex += 1) {
    const row: CellValue[] = [];
    for (let colIndex = 0; colIndex < columns; colIndex += 1) {
      const nextValue = wholeNumber
        ? integerMin + Math.floor(Math.random() * ((integerMax - integerMin) + 1))
        : minValue + (Math.random() * (maxValue - minValue));
      row.push(ctx.numeric.fromNumber(nextValue));
    }
    values.push(row);
  }

  return createArrayValue({
    height: rows,
    width: columns,
    values,
  });
}

function createExpandedArrayValue(
  source: ArrayLikeData,
  rows: number,
  columns: number,
  padWith: CellValue,
): FormulaResult | SpreadsheetError {
  if (rows < source.height || columns < source.width) {
    return new SpreadsheetError(ErrorType.VALUE);
  }

  return createArrayValue({
    height: rows,
    width: columns,
    values: Array.from({ length: rows }, (_, rowIndex) => (
      Array.from({ length: columns }, (_, colIndex) => (
        rowIndex < source.height && colIndex < source.width
          ? (source.values[rowIndex]?.[colIndex] ?? null)
          : padWith
      ))
    )),
  });
}

function resolveIndirectReference(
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

function createTransposedArrayValue(source: ArrayLikeData): FormulaResult {
  const values: CellValue[][] = [];

  for (let colIndex = 0; colIndex < source.width; colIndex += 1) {
    const row: CellValue[] = [];
    for (let rowIndex = 0; rowIndex < source.height; rowIndex += 1) {
      row.push(source.values[rowIndex]?.[colIndex] ?? null);
    }
    values.push(row);
  }

  return createArrayValue({
    height: source.width,
    width: source.height,
    values,
  });
}

function shouldIgnoreFlattenedValue(
  value: CellValue,
  ignoreMode: FlattenIgnoreMode,
): boolean {
  if ((ignoreMode === 1 || ignoreMode === 3) && isBlankValue(value)) {
    return true;
  }
  if ((ignoreMode === 2 || ignoreMode === 3) && isError(value)) {
    return true;
  }
  return false;
}

function materializeFlattenValue(value: CellValue, ignoreMode: FlattenIgnoreMode): CellValue {
  // Excel materializes blank cells as 0 when blanks are not ignored (ignoreMode 0 or 2).
  // Cast: JS numeric 0 is valid at runtime even though the strict CellValue type requires NumericValue.
  if (isBlankValue(value) && ignoreMode !== 1 && ignoreMode !== 3) {
    return 0 as unknown as CellValue;
  }
  return value;
}

function createFlattenedArrayValue(
  source: ArrayLikeData,
  orientation: SortAxis,
  ignoreMode: FlattenIgnoreMode,
  scanByColumn: boolean,
): FormulaResult {
  const flattened: CellValue[] = [];

  if (scanByColumn) {
    for (let colIndex = 0; colIndex < source.width; colIndex += 1) {
      for (let rowIndex = 0; rowIndex < source.height; rowIndex += 1) {
        const value = source.values[rowIndex]?.[colIndex] ?? null;
        if (shouldIgnoreFlattenedValue(value, ignoreMode)) continue;
        flattened.push(materializeFlattenValue(value, ignoreMode));
      }
    }
  } else {
    for (let rowIndex = 0; rowIndex < source.height; rowIndex += 1) {
      for (let colIndex = 0; colIndex < source.width; colIndex += 1) {
        const value = source.values[rowIndex]?.[colIndex] ?? null;
        if (shouldIgnoreFlattenedValue(value, ignoreMode)) continue;
        flattened.push(materializeFlattenValue(value, ignoreMode));
      }
    }
  }

  if (flattened.length === 0) {
    return new SpreadsheetError(ErrorType.CALC);
  }

  return orientation === "col"
    ? createArrayValue({
      height: flattened.length,
      width: 1,
      values: flattened.map((value) => [value]),
    })
    : createArrayValue({
      height: 1,
      width: flattened.length,
      values: [flattened],
    });
}

function getWrapVectorValues(source: ArrayLikeData): CellValue[] | SpreadsheetError {
  if (source.height === 1) {
    return source.values[0]?.slice(0, source.width) ?? [];
  }
  if (source.width === 1) {
    return createSequentialIndexes(source.height).map((rowIndex) => {
      return source.values[rowIndex]?.[0] ?? null;
    });
  }
  return new SpreadsheetError(ErrorType.VALUE);
}

function resolveWrapPadValue(
  arg: ASTNode | undefined,
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): CellValue | SpreadsheetError {
  if (!arg || arg.type === "omitted") {
    return new SpreadsheetError(ErrorType.NA);
  }

  const value = evaluate(arg, ctx);
  if (!isArrayLikeValue(value)) return value;
  if (value.height !== 1 || value.width !== 1) {
    return new SpreadsheetError(ErrorType.VALUE);
  }
  return value.values[0]?.[0] ?? null;
}

function createWrappedArrayValue(
  vector: CellValue[],
  wrapCount: number,
  orientation: SortAxis,
  padWith: CellValue,
): FormulaResult {
  const height = orientation === "row"
    ? Math.ceil(vector.length / wrapCount)
    : Math.min(wrapCount, vector.length);
  const width = orientation === "row"
    ? Math.min(wrapCount, vector.length)
    : Math.ceil(vector.length / wrapCount);

  const values = Array.from({ length: height }, () => {
    return Array.from({ length: width }, () => padWith);
  });

  for (let index = 0; index < vector.length; index += 1) {
    const rowIndex = orientation === "row"
      ? Math.floor(index / wrapCount)
      : index % wrapCount;
    const colIndex = orientation === "row"
      ? index % wrapCount
      : Math.floor(index / wrapCount);
    values[rowIndex]![colIndex] = vector[index] ?? null;
  }

  return createArrayValue({
    height,
    width,
    values,
  });
}

function resolveLambdaDefinitionForInvocation(
  lambdaArg: ASTNode,
  lambdaArity: number,
  missingLambdaError: ErrorType,
): FormulaLambdaDefinition | SpreadsheetError {
  const lambda = extractLambdaDefinition(lambdaArg);
  if (lambda === null) {
    return new SpreadsheetError(missingLambdaError);
  }
  if (isError(lambda)) return lambda;
  if (lambda.params.length !== lambdaArity) {
    return new SpreadsheetError(ErrorType.VALUE, "Incorrect Parameters");
  }
  return lambda;
}

function resolveLambdaScalarOutput(
  result: FormulaResult,
): CellValue | SpreadsheetError {
  if (isArrayLikeValue(result)) {
    const scalar = getArrayLikeScalarValue(result);
    return isError(scalar)
      ? new SpreadsheetError(ErrorType.CALC)
      : scalar;
  }

  return result;
}

function resolveSharedArrayShape(
  sources: ArrayLikeData[],
): { height: number; width: number } | SpreadsheetError {
  const [firstSource, ...restSources] = sources;
  if (!firstSource) return new SpreadsheetError(ErrorType.VALUE);

  for (const source of restSources) {
    if (source.height !== firstSource.height || source.width !== firstSource.width) {
      return new SpreadsheetError(ErrorType.VALUE);
    }
  }

  return {
    height: firstSource.height,
    width: firstSource.width,
  };
}

function sliceArrayLikeAxisItem(
  source: ArrayLikeResultData,
  axis: SortAxis,
  index: number,
): FormulaResult | SpreadsheetError {
  return axis === "row"
    ? sliceArrayLikeValue(source, index + 1, 1, 1, source.width)
    : sliceArrayLikeValue(source, 1, index + 1, source.height, 1);
}

function createAxisLambdaArrayValue(
  source: ArrayLikeResultData,
  axis: SortAxis,
  lambdaArg: ASTNode,
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): FormulaResult | SpreadsheetError {
  const itemCount = axis === "row" ? source.height : source.width;
  const lambda = resolveLambdaDefinitionForInvocation(
    lambdaArg,
    1,
    ErrorType.CALC,
  );
  if (isError(lambda)) return lambda;
  const invoke = createLambdaInvoker(lambda, ctx, evaluate);
  const lambdaArgs: [FormulaResult] = [null];
  const scalarValues: CellValue[] = [];

  for (let index = 0; index < itemCount; index += 1) {
    const slice = sliceArrayLikeAxisItem(source, axis, index);
    if (isError(slice)) return slice;

    lambdaArgs[0] = slice;
    const value = resolveLambdaScalarOutput(invoke(lambdaArgs));
    if (isError(value)) return value;
    scalarValues.push(value);
  }

  return axis === "row"
    ? createArrayValue({
      height: itemCount,
      width: 1,
      values: scalarValues.map((value) => [value]),
    })
    : createArrayValue({
      height: 1,
      width: itemCount,
      values: [scalarValues],
    });
}

function createMappedLambdaArrayValue(
  sources: ArrayLikeData[],
  lambda: FormulaLambdaDefinition,
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): FormulaResult | SpreadsheetError {
  const shape = resolveSharedArrayShape(sources);
  if (isError(shape)) return shape;
  const invoke = createLambdaInvoker(lambda, ctx, evaluate);
  const lambdaArgs = new Array<FormulaResult>(sources.length);

  const values: CellValue[][] = [];
  for (let rowIndex = 0; rowIndex < shape.height; rowIndex += 1) {
    const row: CellValue[] = [];
    for (let colIndex = 0; colIndex < shape.width; colIndex += 1) {
      for (let sourceIndex = 0; sourceIndex < sources.length; sourceIndex += 1) {
        lambdaArgs[sourceIndex] = sources[sourceIndex]!.values[rowIndex]?.[colIndex] ?? null;
      }
      const lambdaResult = invoke(lambdaArgs);
      const value = resolveLambdaScalarOutput(lambdaResult);
      if (isError(value)) return value;
      row.push(value);
    }
    values.push(row);
  }

  return createArrayValue({
    height: shape.height,
    width: shape.width,
    values,
  });
}

function resolveAccumulatorInitialState(
  arg: ASTNode | undefined,
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): { accumulator: FormulaResult; hasAccumulator: boolean } | SpreadsheetError {
  if (arg && arg.type !== "omitted") {
    const accumulator = evaluate(arg, ctx);
    if (isError(accumulator)) return accumulator;
    return { accumulator, hasAccumulator: true };
  }

  return { accumulator: null, hasAccumulator: false };
}

function foldArrayWithLambda(
  source: ArrayLikeData,
  initialArg: ASTNode | undefined,
  lambdaArg: ASTNode,
  mode: "reduce" | "scan",
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): FormulaResult | SpreadsheetError {
  const lambda = resolveLambdaDefinitionForInvocation(lambdaArg, 2, ErrorType.VALUE);
  if (isError(lambda)) return lambda;
  const invoke = createLambdaInvoker(lambda, ctx, evaluate);
  const lambdaArgs: [FormulaResult, FormulaResult] = [null, null];

  const initialState = resolveAccumulatorInitialState(initialArg, ctx, evaluate);
  if (isError(initialState)) return initialState;

  let { accumulator, hasAccumulator } = initialState;
  const values: CellValue[][] = [];

  for (let rowIndex = 0; rowIndex < source.height; rowIndex += 1) {
    const row: CellValue[] = [];
    for (let colIndex = 0; colIndex < source.width; colIndex += 1) {
      const value = source.values[rowIndex]?.[colIndex] ?? null;

      if (!hasAccumulator) {
        accumulator = value;
        hasAccumulator = true;
      } else {
        lambdaArgs[0] = accumulator;
        lambdaArgs[1] = value;
        accumulator = invoke(lambdaArgs);
        if (isError(accumulator)) return accumulator;
      }

      if (mode === "scan") {
        const outputValue = resolveLambdaScalarOutput(accumulator);
        if (isError(outputValue)) return outputValue;
        row.push(outputValue);
      }
    }

    if (mode === "scan") {
      values.push(row);
    }
  }

  if (mode === "scan") {
    return createArrayValue({
      height: source.height,
      width: source.width,
      values,
    });
  }

  return accumulator;
}

function evaluateLambdaScalarResult(
  lambdaArg: ASTNode,
  lambdaArgs: FormulaResult[],
  lambdaArity: number,
  missingLambdaError: ErrorType,
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): CellValue | SpreadsheetError {
  const lambda = resolveLambdaDefinitionForInvocation(
    lambdaArg,
    lambdaArity,
    missingLambdaError,
  );
  if (isError(lambda)) return lambda;

  const result = invokeLambda(lambda, lambdaArgs, ctx, evaluate);
  return resolveLambdaScalarOutput(result);
}

function createHStackArrayValue(sources: ArrayLikeData[]): FormulaResult {
  const height = Math.max(...sources.map((source) => source.height));
  const width = sources.reduce((sum, source) => sum + source.width, 0);
  const values: CellValue[][] = [];

  for (let rowIndex = 0; rowIndex < height; rowIndex += 1) {
    const row: CellValue[] = [];

    for (const source of sources) {
      for (let colIndex = 0; colIndex < source.width; colIndex += 1) {
        if (rowIndex < source.height) {
          // Excel materializes blank source cells as 0 in HSTACK output
          const cell = source.values[rowIndex]?.[colIndex] ?? null;
          row.push(isBlankValue(cell) ? numberBackend.fromNumber(0) : cell);
        } else {
          row.push(new SpreadsheetError(ErrorType.NA));
        }
      }
    }

    values.push(row);
  }

  return createArrayValue({
    height,
    width,
    values,
  });
}

function createVStackArrayValue(sources: ArrayLikeData[]): FormulaResult {
  const height = sources.reduce((sum, source) => sum + source.height, 0);
  const width = Math.max(...sources.map((source) => source.width));
  const values: CellValue[][] = [];

  for (const source of sources) {
    for (let rowIndex = 0; rowIndex < source.height; rowIndex += 1) {
      const row: CellValue[] = [];

      for (let colIndex = 0; colIndex < width; colIndex += 1) {
        if (colIndex < source.width) {
          row.push(source.values[rowIndex]?.[colIndex] ?? null);
        } else {
          row.push(new SpreadsheetError(ErrorType.NA));
        }
      }

      values.push(row);
    }
  }

  return createArrayValue({
    height,
    width,
    values,
  });
}

function createSequentialIndexes(length: number): number[] {
  return Array.from({ length }, (_, index) => index);
}

function resolveFilterAxis(
  source: ArrayLikeData,
  include: ArrayLikeData,
): SortAxis | SpreadsheetError {
  if (include.height === source.height && include.width === 1) {
    return "row";
  }
  if (include.height === 1 && include.width === source.width) {
    return "col";
  }
  return new SpreadsheetError(ErrorType.VALUE);
}

function isFilterIncludeValue(
  value: CellValue,
  numeric: EvalContext["numeric"],
): boolean | SpreadsheetError {
  if (value === null || value === "") return false;
  if (typeof value === "boolean") return value;
  if (typeof value === "number") return value !== 0;
  if (isNumericValue(value)) return !numeric.isZero(value);
  // Excel: non-boolean text in include raises #VALUE!
  if (typeof value === "string") return new SpreadsheetError(ErrorType.VALUE);
  return isError(value) ? value : false;
}

function getFilterIndexes(
  include: ArrayLikeData,
  axis: SortAxis,
  ctx: EvalContext,
): number[] | SpreadsheetError {
  const indexes: number[] = [];
  const length = axis === "row" ? include.height : include.width;

  for (let index = 0; index < length; index += 1) {
    const value = axis === "row"
      ? include.values[index]?.[0] ?? null
      : include.values[0]?.[index] ?? null;
    if (isError(value)) return value;
    const truthy = isFilterIncludeValue(value, ctx.numeric);
    if (isError(truthy)) return truthy;
    if (truthy) {
      indexes.push(index);
    }
  }

  return indexes;
}

function isBlankValue(value: FormulaResult): boolean {
  return value === null || value === "";
}

function toLookupNumber(value: FormulaResult, ctx: EvalContext): number | null {
  if (typeof value === "number") return value;
  if (isNumericValue(value)) return ctx.numeric.toApproxNumber(value);
  return null;
}

function compileWildcardPattern(pattern: string): RegExp {
  let source = "^";
  for (let index = 0; index < pattern.length; index++) {
    const char = pattern[index];
    if (char === "~") {
      const next = pattern[index + 1];
      if (next === "*" || next === "?" || next === "~") {
        source += escapeRegExp(next);
        index += 1;
        continue;
      }
      source += escapeRegExp(char);
      continue;
    }
    if (char === "*") {
      source += ".*";
      continue;
    }
    if (char === "?") {
      source += ".";
      continue;
    }
    source += escapeRegExp(char);
  }
  source += "$";
  return new RegExp(source, "i");
}

function escapeRegExp(text: string): string {
  return text.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

function textHasWildcard(text: string): boolean {
  for (let index = 0; index < text.length; index++) {
    const char = text[index];
    if (char === "~") {
      index += 1;
      continue;
    }
    if (char === "*" || char === "?") return true;
  }
  return false;
}

function valuesEqualExact(
  lookupValue: FormulaResult,
  candidate: FormulaResult,
  ctx: EvalContext,
  options: {
    allowWildcards?: boolean;
  } = {},
): boolean {
  const allowWildcards = options.allowWildcards ?? true;
  if (isError(candidate)) return false;
  if (isBlankValue(lookupValue)) return isBlankValue(candidate);

  const lookupNumber = toLookupNumber(lookupValue, ctx);
  const candidateNumber = toLookupNumber(candidate, ctx);
  if (lookupNumber !== null || candidateNumber !== null) {
    return lookupNumber !== null
      && candidateNumber !== null
      && lookupNumber === candidateNumber;
  }

  if (typeof lookupValue === "boolean" || typeof candidate === "boolean") {
    return typeof lookupValue === "boolean"
      && typeof candidate === "boolean"
      && lookupValue === candidate;
  }

  const lookupText = String(lookupValue ?? "");
  const candidateText = String(candidate ?? "");
  if (allowWildcards && textHasWildcard(lookupText)) {
    return compileWildcardPattern(lookupText).test(candidateText);
  }
  return lookupText.localeCompare(candidateText, undefined, { sensitivity: "accent" }) === 0;
}

function getSearchDirection(searchMode: SearchMode): -1 | 1 {
  return searchMode < 0 ? -1 : 1;
}

function findExactMatchIndex(
  lookupValue: FormulaResult,
  vector: FormulaResult[],
  ctx: EvalContext,
  direction: -1 | 1,
  allowWildcards: boolean,
): number | SpreadsheetError {
  if (isError(lookupValue)) return lookupValue;

  if (direction === 1) {
    for (let index = 0; index < vector.length; index++) {
      if (valuesEqualExact(lookupValue, vector[index], ctx, { allowWildcards })) {
        return index;
      }
    }
  } else {
    for (let index = vector.length - 1; index >= 0; index--) {
      if (valuesEqualExact(lookupValue, vector[index], ctx, { allowWildcards })) {
        return index;
      }
    }
  }

  return new SpreadsheetError(ErrorType.NA);
}

function findNearestMatchIndex(
  lookupValue: FormulaResult,
  vector: FormulaResult[],
  mode: -1 | 1,
  ctx: EvalContext,
): number | SpreadsheetError {
  if (isError(lookupValue)) return lookupValue;

  let bestIndex = -1;
  for (let index = 0; index < vector.length; index++) {
    const candidate = vector[index];
    const comparison = compareLookupValues(candidate, lookupValue, ctx);
    if (comparison === null || comparison === 0) continue;

    if (mode === -1 && comparison < 0) {
      if (bestIndex < 0) {
        bestIndex = index;
        continue;
      }
      const bestComparison = compareLookupValues(candidate, vector[bestIndex], ctx);
      if (bestComparison !== null && bestComparison > 0) {
        bestIndex = index;
      }
      continue;
    }

    if (mode === 1 && comparison > 0) {
      if (bestIndex < 0) {
        bestIndex = index;
        continue;
      }
      const bestComparison = compareLookupValues(candidate, vector[bestIndex], ctx);
      if (bestComparison !== null && bestComparison < 0) {
        bestIndex = index;
      }
    }
  }

  return bestIndex >= 0 ? bestIndex : new SpreadsheetError(ErrorType.NA);
}

/**
 * Binary search for the nearest-below (`mode=-1`) or nearest-above (`mode=1`)
 * match on a sorted vector.
 *
 * Assumes the vector is sorted ascending when `ascending=true`, descending
 * otherwise.  Returns the 0-based index of the best match, or `#N/A` if
 * no qualifying element exists.
 *
 * This is intentionally different from `findNearestMatchIndex` (linear scan).
 * Tests that pass `search_mode=2/-2` rely on this function so they would fail
 * if the linear fallback were used for approximate results.
 */
function findNearestMatchBinary(
  lookupValue: FormulaResult,
  vector: FormulaResult[],
  mode: -1 | 1,
  ascending: boolean,
  ctx: EvalContext,
): number | SpreadsheetError {
  if (isError(lookupValue)) return lookupValue;

  // For ascending sort + mode=-1: find the rightmost element <= lookup.
  // For ascending sort + mode=1:  find the leftmost  element >= lookup.
  // For descending sort: mirror the above (swap mode vs data direction).

  let lo = 0;
  let hi = vector.length - 1;
  let best = -1;

  while (lo <= hi) {
    const mid = (lo + hi) >> 1;
    const candidate = vector[mid];
    const cmp = compareLookupValues(candidate, lookupValue, ctx);
    if (cmp === null) {
      // type mismatch — cannot binary-search across type boundary; fall through
      // by treating as "less than" so we continue the scan
      if (ascending) hi = mid - 1; else lo = mid + 1;
      continue;
    }

    if (cmp === 0) {
      // exact hit; keep it and search the appropriate side for boundary
      best = mid;
      if (ascending) {
        if (mode === -1) lo = mid + 1; // find rightmost equal-or-below
        else hi = mid - 1;             // find leftmost equal-or-above
      } else {
        if (mode === -1) hi = mid - 1; // descending: rightmost <= means going left
        else lo = mid + 1;
      }
      continue;
    }

    // cmp > 0: candidate > lookup  |  cmp < 0: candidate < lookup
    if (ascending) {
      if (cmp < 0) {
        // candidate < lookup
        if (mode === -1) best = mid; // qualifies as "below"
        lo = mid + 1;
      } else {
        // candidate > lookup
        if (mode === 1) best = mid;  // qualifies as "above"
        hi = mid - 1;
      }
    } else {
      // descending: cmp > 0 means candidate is larger, appears earlier
      if (cmp > 0) {
        // candidate > lookup (appears early in descending list)
        if (mode === 1) best = mid;  // qualifies as "above"
        lo = mid + 1;
      } else {
        // candidate < lookup
        if (mode === -1) best = mid; // qualifies as "below"
        hi = mid - 1;
      }
    }
  }

  return best >= 0 ? best : new SpreadsheetError(ErrorType.NA);
}

function findXMatchIndex(
  lookupValue: FormulaResult,
  vector: FormulaResult[],
  matchMode: XMatchMode,
  searchMode: SearchMode,
  ctx: EvalContext,
): number | SpreadsheetError {
  const exact = findExactMatchIndex(
    lookupValue,
    vector,
    ctx,
    getSearchDirection(searchMode),
    matchMode === 2,
  );
  if (!isError(exact)) return exact;

  if (matchMode === 0 || matchMode === 2) {
    return exact;
  }

  // Use binary search when search_mode specifies sorted data.
  if (searchMode === 2 || searchMode === -2) {
    return findNearestMatchBinary(
      lookupValue,
      vector,
      matchMode,
      searchMode === 2,
      ctx,
    );
  }

  return findNearestMatchIndex(lookupValue, vector, matchMode, ctx);
}

function resolveLookupIndex(
  lookupValue: FormulaResult,
  vector: readonly FormulaResult[],
  search: LookupSearchSpec,
  ctx: EvalContext,
): number | SpreadsheetError {
  if (search.kind === "match") {
    return findMatchIndex(lookupValue, vector as FormulaResult[], search.mode, ctx);
  }

  return findXMatchIndex(
    lookupValue,
    vector as FormulaResult[],
    search.matchMode,
    search.searchMode,
    ctx,
  );
}

function liftLookupIndexResult(
  values: readonly FormulaResult[],
  vector: readonly FormulaResult[],
  ctx: EvalContext,
  resolveSearch: (
    cells: readonly CellValue[],
    ctx: EvalContext,
  ) => LookupSearchSpec | SpreadsheetError,
): FormulaResult {
  return liftFormulaResults(values, (cells) => {
    const search = resolveSearch(cells, ctx);
    if (isError(search)) return search;

    const matchIndex = resolveLookupIndex(cells[0] ?? null, vector, search, ctx);
    return isError(matchIndex) ? matchIndex : ctx.numeric.fromNumber(matchIndex + 1);
  });
}

function compareLookupValues(
  left: FormulaResult,
  right: FormulaResult,
  ctx: EvalContext,
): number | null {
  if (isError(left) || isError(right)) return null;
  if (isBlankValue(left) && isBlankValue(right)) return 0;

  const leftNumber = toLookupNumber(left, ctx);
  const rightNumber = toLookupNumber(right, ctx);
  if (leftNumber !== null || rightNumber !== null) {
    if (leftNumber === null || rightNumber === null) return null;
    return leftNumber === rightNumber ? 0 : (leftNumber < rightNumber ? -1 : 1);
  }

  if (typeof left === "boolean" || typeof right === "boolean") {
    if (typeof left !== "boolean" || typeof right !== "boolean") return null;
    if (left === right) return 0;
    return left ? 1 : -1;
  }

  const leftText = String(left ?? "").toLocaleLowerCase();
  const rightText = String(right ?? "").toLocaleLowerCase();
  return leftText === rightText ? 0 : (leftText < rightText ? -1 : 1);
}

function getSortValueRank(value: FormulaResult, ctx: EvalContext): number {
  if (isBlankValue(value)) return 4;
  if (isError(value)) return 3;
  if (typeof value === "boolean") return 2;
  if (toLookupNumber(value, ctx) !== null) return 0;
  return 1;
}

function prepareSortValue(
  value: FormulaResult,
  ctx: EvalContext,
): PreparedSortValue {
  const isBlank = isBlankValue(value);
  const isValueError = isError(value);
  const numberValue = toLookupNumber(value, ctx);
  const hasNumber = numberValue !== null;
  const isBoolean = typeof value === "boolean";

  return {
    rank: getSortValueRank(value, ctx),
    isBlank,
    hasNumber,
    numberValue: numberValue ?? 0,
    isBoolean,
    booleanValue: isBoolean ? value : false,
    isError: isValueError,
    errorType: isValueError ? value.type : null,
    textValue: String(value ?? "").toLocaleLowerCase(),
  };
}

function comparePreparedSortValues(
  left: PreparedSortValue,
  right: PreparedSortValue,
): number {
  if (!left.isError && !right.isError) {
    if (left.isBlank && right.isBlank) {
      return 0;
    }

    if (left.hasNumber || right.hasNumber) {
      if (left.hasNumber && right.hasNumber) {
        if (left.numberValue === right.numberValue) return 0;
        return left.numberValue < right.numberValue ? -1 : 1;
      }
    } else if (left.isBoolean || right.isBoolean) {
      if (left.isBoolean && right.isBoolean) {
        if (left.booleanValue === right.booleanValue) return 0;
        return left.booleanValue ? 1 : -1;
      }
    } else {
      if (left.textValue === right.textValue) return 0;
      return left.textValue < right.textValue ? -1 : 1;
    }
  }

  if (left.rank !== right.rank) {
    return left.rank < right.rank ? -1 : 1;
  }

  if (left.isError && right.isError) {
    if (left.errorType === right.errorType) return 0;
    return left.errorType! < right.errorType! ? -1 : 1;
  }

  return 0;
}

function sortIndexes(
  length: number,
  criteria: Array<{ values: CellValue[]; order: SortOrder }>,
  ctx: EvalContext,
): number[] {
  const preparedCriteria = criteria.map((criterion) => ({
    order: criterion.order,
    values: criterion.values.map((value) => prepareSortValue(value, ctx)),
  }));
  const indexes = new Array<number>(length);
  for (let index = 0; index < length; index += 1) {
    indexes[index] = index;
  }

  return indexes.sort((leftIndex, rightIndex) => {
    for (const criterion of preparedCriteria) {
      const comparison = comparePreparedSortValues(
        criterion.values[leftIndex]!,
        criterion.values[rightIndex]!,
      );
      if (comparison !== 0) return comparison * criterion.order;
    }
    return leftIndex - rightIndex;
  });
}

function getSortByAxis(
  source: ArrayLikeData,
  byArray: ArrayLikeData,
): SortAxis | SpreadsheetError {
  const matchesRows = byArray.height === source.height && byArray.width === 1;
  const matchesCols = byArray.height === 1 && byArray.width === source.width;
  if (matchesRows && !matchesCols) return "row";
  if (matchesCols && !matchesRows) return "col";
  if (matchesRows && matchesCols) return "row";
  return new SpreadsheetError(ErrorType.VALUE);
}

function resolveSortByVector(
  source: ArrayLikeData,
  byArray: ArrayLikeData,
  axis: SortAxis | null,
): { axis: SortAxis; values: CellValue[] } | SpreadsheetError {
  const nextAxis = axis ?? getSortByAxis(source, byArray);
  if (isError(nextAxis)) return nextAxis;

  if (nextAxis === "row") {
    if (byArray.height !== source.height || byArray.width !== 1) {
      return new SpreadsheetError(ErrorType.VALUE);
    }
    return {
      axis: nextAxis,
      values: byArray.values.map((row) => row[0] ?? null),
    };
  }

  if (byArray.height !== 1 || byArray.width !== source.width) {
    return new SpreadsheetError(ErrorType.VALUE);
  }

  return {
    axis: nextAxis,
    values: byArray.values[0]?.slice(0, source.width) ?? [],
  };
}

function tryResolveSortByVector(
  arg: ASTNode,
  source: ArrayLikeData,
  axis: SortAxis | null,
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): { axis: SortAxis; values: CellValue[] } | null {
  const byArray = resolveArrayLikeOperand(arg, ctx, evaluate);
  if (isError(byArray)) return null;

  const vector = resolveSortByVector(source, byArray, axis);
  return isError(vector) ? null : vector;
}

function buildArraySliceIdentityKey(
  source: ArrayLikeData,
  axis: SortAxis,
  index: number,
  ctx: EvalContext,
): string {
  const itemLength = axis === "row" ? source.width : source.height;
  if (itemLength === 0) return "";

  if (itemLength === 1) {
    return axis === "row"
      ? serializeArrayIdentityValue(source.values[index]?.[0] ?? null, ctx)
      : serializeArrayIdentityValue(source.values[0]?.[index] ?? null, ctx);
  }

  let key = "";
  for (let itemIndex = 0; itemIndex < itemLength; itemIndex += 1) {
    if (itemIndex > 0) {
      key += "\u001f";
    }

    const value = axis === "row"
      ? source.values[index]?.[itemIndex] ?? null
      : source.values[itemIndex]?.[index] ?? null;
    key += serializeArrayIdentityValue(value, ctx);
  }

  return key;
}

function serializeNumericIdentity(
  value: FormulaResult,
  ctx: EvalContext,
): string | null {
  if (typeof value === "number") {
    return ctx.numeric.toCanonicalString(ctx.numeric.fromNumber(value));
  }
  if (isNumericValue(value)) {
    return ctx.numeric.toCanonicalString(value);
  }
  return null;
}

function serializeArrayIdentityValue(
  value: FormulaResult,
  ctx: EvalContext,
): string {
  if (isBlankValue(value)) return "blank";
  if (isError(value)) return `error:${value.type}`;

  const numeric = serializeNumericIdentity(value, ctx);
  if (numeric !== null) return `number:${numeric}`;
  if (typeof value === "boolean") return `boolean:${value ? "true" : "false"}`;

  return `text:${String(value ?? "").toLocaleLowerCase()}`;
}

function getUniqueIndexes(
  source: ArrayLikeData,
  axis: SortAxis,
  exactlyOnce: boolean,
  ctx: EvalContext,
): number[] | SpreadsheetError {
  const itemCount = axis === "row" ? source.height : source.width;
  const indexes: number[] = [];
  if (!exactlyOnce) {
    const seen = new Set<string>();

    for (let index = 0; index < itemCount; index += 1) {
      const key = buildArraySliceIdentityKey(source, axis, index, ctx);
      if (seen.has(key)) continue;
      seen.add(key);
      indexes.push(index);
    }

    return indexes.length > 0
      ? indexes
      : new SpreadsheetError(ErrorType.CALC);
  }

  const entries = new Map<string, { count: number; index: number }>();
  const orderedKeys: string[] = [];

  for (let index = 0; index < itemCount; index += 1) {
    const key = buildArraySliceIdentityKey(source, axis, index, ctx);
    const existing = entries.get(key);
    if (existing) {
      existing.count += 1;
      continue;
    }

    entries.set(key, { count: 1, index });
    orderedKeys.push(key);
  }

  for (const key of orderedKeys) {
    const entry = entries.get(key);
    if (entry?.count === 1) {
      indexes.push(entry.index);
    }
  }

  return indexes.length > 0
    ? indexes
    : new SpreadsheetError(ErrorType.CALC);
}

function findMatchIndex(
  lookupValue: FormulaResult,
  vector: FormulaResult[],
  mode: MatchMode,
  ctx: EvalContext,
): number | SpreadsheetError {
  if (isError(lookupValue)) return lookupValue;

  if (mode === 0) {
    for (let index = 0; index < vector.length; index++) {
      if (valuesEqualExact(lookupValue, vector[index], ctx)) {
        return index;
      }
    }
    return new SpreadsheetError(ErrorType.NA);
  }

  let bestIndex = -1;
  for (let index = 0; index < vector.length; index++) {
    const candidate = vector[index];
    const comparison = compareLookupValues(candidate, lookupValue, ctx);
    if (comparison === null) continue;

    if (mode === 1) {
      if (comparison <= 0) {
        bestIndex = index;
        continue;
      }
      break;
    }

    if (comparison >= 0) {
      bestIndex = index;
      continue;
    }
    break;
  }

  return bestIndex >= 0 ? bestIndex : new SpreadsheetError(ErrorType.NA);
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

function buildAddressResult(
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

function getAddressSheetPrefix(sheetValue: CellValue): string {
  const sheetName = String(sheetValue ?? "");
  return sheetName.includes(" ")
    ? `'${sheetName}'!`
    : `${sheetName}!`;
}

function isApproximateLookupValue(
  value: CellValue,
  ctx: EvalContext,
): boolean {
  if (value === null || value === "") return false;
  if (typeof value === "boolean") return value;

  const numeric = toLookupNumber(value, ctx);
  if (numeric !== null) return numeric !== 0;

  if (typeof value === "string") {
    const normalized = value.trim().toLowerCase();
    if (normalized === "false" || normalized === "0") return false;
    return true;
  }

  return true;
}

export const LOOKUP_FUNCTIONS: FormulaFunctionDefinition[] = [
  {
    id: "choose",
    canonicalName: "CHOOSE",
    category: "lookup",
    localizedNames: {
      en: ["CHOOSE"],
      fr: ["CHOISIR"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length < 2) return new SpreadsheetError(ErrorType.VALUE);
      const index = getCountArg(evaluate(args[0], ctx), ctx);
      if (isError(index)) return index;
      if (index < 1 || index >= args.length) return new SpreadsheetError(ErrorType.VALUE);
      const ref = resolveReferenceData(args[index], ctx);
      if (!isError(ref)) return ref as unknown as CellValue;
      return evaluate(args[index], ctx);
    },
  },
  {
    id: "row",
    canonicalName: "ROW",
    category: "lookup",
    localizedNames: {
      en: ["ROW"],
      fr: ["LIGNE"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length > 1) return new SpreadsheetError(ErrorType.VALUE);
      if (args.length === 0) {
        const row = getCurrentCellIndex(ctx, "row");
        return isError(row) ? row : ctx.numeric.fromNumber(row + 1);
      }
      // For a multi-row reference, Excel spills a vertical array of row numbers.
      const ref = resolveReferenceOperand(args[0], ctx, evaluate);
      if (isError(ref)) return ref;
      if (ref.height > 1) {
        return createArrayValue({
          height: ref.height,
          width: 1,
          values: Array.from({ length: ref.height }, (_, i) => [
            ctx.numeric.fromNumber(ref.startRow + i + 1),
          ]),
        });
      }
      return ctx.numeric.fromNumber(ref.startRow + 1);
    },
  },
  {
    id: "rows",
    canonicalName: "ROWS",
    category: "lookup",
    localizedNames: {
      en: ["ROWS"],
      fr: ["LIGNES"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const ref = resolveArrayLikeOperand(args[0], ctx, evaluate);
      return isError(ref) ? ref : ctx.numeric.fromNumber(ref.height);
    },
  },
  {
    id: "column",
    canonicalName: "COLUMN",
    category: "lookup",
    localizedNames: {
      en: ["COLUMN"],
      fr: ["COLONNE"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length > 1) return new SpreadsheetError(ErrorType.VALUE);
      if (args.length === 0) {
        const col = getCurrentCellIndex(ctx, "col");
        return isError(col) ? col : ctx.numeric.fromNumber(col + 1);
      }
      // For a multi-column reference, Excel spills a horizontal array of column numbers.
      const ref = resolveReferenceOperand(args[0], ctx, evaluate);
      if (isError(ref)) return ref;
      if (ref.width > 1) {
        return createArrayValue({
          height: 1,
          width: ref.width,
          values: [
            Array.from({ length: ref.width }, (_, i) =>
              ctx.numeric.fromNumber(ref.startCol + i + 1),
            ),
          ],
        });
      }
      return ctx.numeric.fromNumber(ref.startCol + 1);
    },
  },
  {
    id: "columns",
    canonicalName: "COLUMNS",
    category: "lookup",
    localizedNames: {
      en: ["COLUMNS"],
      fr: ["COLONNES"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const ref = resolveArrayLikeOperand(args[0], ctx, evaluate);
      return isError(ref) ? ref : ctx.numeric.fromNumber(ref.width);
    },
  },
  {
    id: "offset",
    canonicalName: "OFFSET",
    category: "lookup",
    volatile: true,
    localizedNames: {
      en: ["OFFSET"],
      fr: ["DECALER"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length < 3 || args.length > 5) {
        return new SpreadsheetError(ErrorType.VALUE);
      }

      const base = resolveReferenceOperand(args[0], ctx, evaluate);
      if (isError(base)) return base;

      const rowOffset = getCountArg(evaluate(args[1], ctx), ctx);
      if (isError(rowOffset)) return rowOffset;
      const colOffset = getCountArg(evaluate(args[2], ctx), ctx);
      if (isError(colOffset)) return colOffset;

      const height = getPositiveCountValueArg(args[3], ctx, evaluate);
      if (isError(height)) return height;
      const width = getPositiveCountValueArg(args[4], ctx, evaluate);
      if (isError(width)) return width;

      const startRow = base.startRow + rowOffset;
      const startCol = base.startCol + colOffset;
      const nextHeight = height ?? base.height;
      const nextWidth = width ?? base.width;
      const endRow = startRow + nextHeight - 1;
      const endCol = startCol + nextWidth - 1;

      if (
        startRow < 0
        || startCol < 0
        || endRow > EXCEL_MAX_ROW_INDEX
        || endCol > EXCEL_MAX_COL_INDEX
      ) {
        return new SpreadsheetError(ErrorType.REF);
      }

      return createReferenceValue({
        sheet: base.sheet,
        startRow,
        startCol,
        height: nextHeight,
        width: nextWidth,
        values: ctx.getRangeValues(base.sheet, startRow, startCol, endRow, endCol),
      });
    },
  },
  {
    id: "indirect",
    canonicalName: "INDIRECT",
    category: "lookup",
    volatile: true,
    localizedNames: {
      en: ["INDIRECT"],
      fr: ["INDIRECT"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length < 1 || args.length > 2) {
        return new SpreadsheetError(ErrorType.VALUE);
      }

      const refTextValue = evaluate(args[0], ctx);
      if (isError(refTextValue)) return refTextValue;
      const refTextScalar = isArrayLikeValue(refTextValue)
        ? getArrayLikeScalarValue(refTextValue)
        : refTextValue;
      if (isError(refTextScalar)) return refTextScalar;
      const refText = String(refTextScalar ?? "").trim();

      const a1Style = getLogicalValueArg(args[1], ctx, evaluate, true);
      if (isError(a1Style)) return a1Style;
      return resolveIndirectReference(refText, ctx, a1Style);
    },
  },
  {
    id: "index",
    canonicalName: "INDEX",
    category: "lookup",
    localizedNames: {
      en: ["INDEX"],
      fr: ["INDEX"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length < 2 || args.length > 3) {
        return new SpreadsheetError(ErrorType.VALUE);
      }

      // Try to resolve as a reference first (enables whole-row/whole-col ref
      // return semantics and downstream ref-return flows).  Fall back to any
      // array-like value so that computed arrays (e.g. SEQUENCE output) work too.
      const sourceRef = resolveReferenceData(args[0], ctx);
      const source: FormulaReferenceValue | ReturnType<typeof createArrayValue> | SpreadsheetError = !isError(sourceRef)
        ? sourceRef
        : resolveArrayLikeResultOperand(args[0], ctx, evaluate);
      if (isError(source)) return source;

      let rowIndex = getPositiveIndexArg(args[1], ctx, evaluate);
      if (isError(rowIndex)) return rowIndex;
      let colIndex = getPositiveIndexArg(args[2], ctx, evaluate);
      if (isError(colIndex)) return colIndex;

      const hasColumnArg = args.length >= 3;
      if (!hasColumnArg) {
        if (source.height === 1) {
          colIndex = rowIndex ?? 1;
          rowIndex = 1;
        } else if (source.width === 1) {
          rowIndex ??= 1;
          colIndex = 1;
        } else {
          rowIndex ??= 1;
          colIndex = 0;
        }
      } else {
        rowIndex ??= 1;
        colIndex ??= 1;
      }

      if (rowIndex === 0 && colIndex === 0) {
        return source as unknown as CellValue;
      }
      if (rowIndex === 0) {
        const slice = sliceArrayLikeValue(source, 1, colIndex, source.height, 1);
        return isError(slice) ? slice : slice as unknown as CellValue;
      }
      if (colIndex === 0) {
        const slice = sliceArrayLikeValue(source, rowIndex, 1, 1, source.width);
        return isError(slice) ? slice : slice as unknown as CellValue;
      }

      const cellSlice = sliceArrayLikeValue(source, rowIndex, colIndex, 1, 1);
      if (isError(cellSlice)) return cellSlice;
      // For a 1x1 reference, unwrap to the scalar cell value
      if (isReferenceValue(cellSlice)) {
        return cellSlice as unknown as CellValue;
      }
      // For a 1x1 computed array, return the scalar value directly
      if (isArrayLikeValue(cellSlice)) {
        return cellSlice.values[0]?.[0] ?? null;
      }
      return cellSlice;
    },
  },
  {
    id: "randarray",
    canonicalName: "RANDARRAY",
    category: "array",
    volatile: true,
    localizedNames: {
      en: ["RANDARRAY"],
      fr: ["RANDARRAY"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length > 5) {
        return new SpreadsheetError(ErrorType.VALUE);
      }

      const rows = getPositiveCountValueArg(args[0], ctx, evaluate);
      if (isError(rows)) return rows;
      const columns = getPositiveCountValueArg(args[1], ctx, evaluate);
      if (isError(columns)) return columns;
      const min = getNumericValueArg(args[2], ctx, evaluate);
      if (isError(min)) return min;
      const max = getNumericValueArg(args[3], ctx, evaluate);
      if (isError(max)) return max;
      const wholeNumber = getLogicalValueArg(args[4], ctx, evaluate, false);
      if (isError(wholeNumber)) return wholeNumber;

      return createRandomArrayValue(
        rows ?? 1,
        columns ?? 1,
        min ?? ctx.numeric.fromNumber(0),
        max ?? ctx.numeric.fromNumber(1),
        wholeNumber,
        ctx,
      );
    },
  },
  {
    id: "sequence",
    canonicalName: "SEQUENCE",
    category: "array",
    impl: (args, ctx, evaluate) => {
      if (args.length < 1 || args.length > 4) {
        return new SpreadsheetError(ErrorType.VALUE);
      }

      const rowsArg = getPositiveCountValueArg(args[0], ctx, evaluate);
      if (isError(rowsArg)) return rowsArg;
      const columnsArg = getPositiveCountValueArg(args[1], ctx, evaluate);
      if (isError(columnsArg)) return columnsArg;
      const startArg = getNumericValueArg(args[2], ctx, evaluate);
      if (isError(startArg)) return startArg;
      const stepArg = getNumericValueArg(args[3], ctx, evaluate);
      if (isError(stepArg)) return stepArg;

      if (rowsArg === null && columnsArg === null && startArg === null && stepArg === null) {
        return new SpreadsheetError(ErrorType.VALUE);
      }

      return createSequenceArrayValue(
        rowsArg ?? 1,
        columnsArg ?? 1,
        startArg ?? ctx.numeric.fromNumber(1),
        stepArg ?? ctx.numeric.fromNumber(1),
        ctx,
      );
    },
  },
  {
    id: "expand",
    canonicalName: "EXPAND",
    category: "array",
    localizedNames: {
      en: ["EXPAND"],
      fr: ["EXPAND"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length < 2 || args.length > 4) {
        return new SpreadsheetError(ErrorType.VALUE);
      }

      const source = resolveArrayLikeOperand(args[0], ctx, evaluate);
      if (isError(source)) return source;

      const rows = getPositiveCountValueArg(args[1], ctx, evaluate);
      if (isError(rows) || rows === null) {
        return rows ?? new SpreadsheetError(ErrorType.VALUE);
      }

      const columns = getPositiveCountValueArg(args[2], ctx, evaluate);
      if (isError(columns)) return columns;

      const padWith = resolveWrapPadValue(args[3], ctx, evaluate);
      if (isError(padWith)) return padWith;

      return createExpandedArrayValue(
        source,
        rows,
        columns ?? source.width,
        padWith,
      );
    },
  },
  {
    id: "transpose",
    canonicalName: "TRANSPOSE",
    category: "array",
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) {
        return new SpreadsheetError(ErrorType.VALUE);
      }

      const source = resolveArrayLikeOperand(args[0], ctx, evaluate);
      if (isError(source)) return source;

      return createTransposedArrayValue(source);
    },
  },
  {
    id: "tocol",
    canonicalName: "TOCOL",
    category: "array",
    impl: (args, ctx, evaluate) => {
      if (args.length < 1 || args.length > 3) {
        return new SpreadsheetError(ErrorType.VALUE);
      }

      const source = resolveArrayLikeOperand(args[0], ctx, evaluate);
      if (isError(source)) return source;

      const ignoreMode = getFlattenIgnoreArg(args[1], ctx, evaluate);
      if (isError(ignoreMode)) return ignoreMode;

      const scanByColumn = getLogicalValueArg(args[2], ctx, evaluate, false);
      if (isError(scanByColumn)) return scanByColumn;

      return createFlattenedArrayValue(source, "col", ignoreMode, scanByColumn);
    },
  },
  {
    id: "torow",
    canonicalName: "TOROW",
    category: "array",
    impl: (args, ctx, evaluate) => {
      if (args.length < 1 || args.length > 3) {
        return new SpreadsheetError(ErrorType.VALUE);
      }

      const source = resolveArrayLikeOperand(args[0], ctx, evaluate);
      if (isError(source)) return source;

      const ignoreMode = getFlattenIgnoreArg(args[1], ctx, evaluate);
      if (isError(ignoreMode)) return ignoreMode;

      const scanByColumn = getLogicalValueArg(args[2], ctx, evaluate, false);
      if (isError(scanByColumn)) return scanByColumn;

      return createFlattenedArrayValue(source, "row", ignoreMode, scanByColumn);
    },
  },
  {
    id: "wraprows",
    canonicalName: "WRAPROWS",
    category: "array",
    impl: (args, ctx, evaluate) => {
      if (args.length < 2 || args.length > 3) {
        return new SpreadsheetError(ErrorType.VALUE);
      }

      const source = resolveArrayLikeOperand(args[0], ctx, evaluate);
      if (isError(source)) return source;

      const vector = getWrapVectorValues(source);
      if (isError(vector)) return vector;

      const wrapCount = getPositiveWrapCountArg(args[1], ctx, evaluate);
      if (isError(wrapCount)) return wrapCount;

      const padWith = resolveWrapPadValue(args[2], ctx, evaluate);
      return createWrappedArrayValue(vector, wrapCount, "row", padWith);
    },
  },
  {
    id: "wrapcols",
    canonicalName: "WRAPCOLS",
    category: "array",
    impl: (args, ctx, evaluate) => {
      if (args.length < 2 || args.length > 3) {
        return new SpreadsheetError(ErrorType.VALUE);
      }

      const source = resolveArrayLikeOperand(args[0], ctx, evaluate);
      if (isError(source)) return source;

      const vector = getWrapVectorValues(source);
      if (isError(vector)) return vector;

      const wrapCount = getPositiveWrapCountArg(args[1], ctx, evaluate);
      if (isError(wrapCount)) return wrapCount;

      const padWith = resolveWrapPadValue(args[2], ctx, evaluate);
      return createWrappedArrayValue(vector, wrapCount, "col", padWith);
    },
  },
  {
    id: "makearray",
    canonicalName: "MAKEARRAY",
    category: "array",
    impl: (args, ctx, evaluate) => {
      if (args.length !== 3) {
        return new SpreadsheetError(ErrorType.VALUE);
      }

      const rows = getPositiveCountValueArg(args[0], ctx, evaluate);
      if (isError(rows) || rows === null) {
        return rows ?? new SpreadsheetError(ErrorType.VALUE);
      }

      const cols = getPositiveCountValueArg(args[1], ctx, evaluate);
      if (isError(cols) || cols === null) {
        return cols ?? new SpreadsheetError(ErrorType.VALUE);
      }

      const values: CellValue[][] = [];
      for (let rowIndex = 0; rowIndex < rows; rowIndex += 1) {
        const row: CellValue[] = [];
        for (let colIndex = 0; colIndex < cols; colIndex += 1) {
          const value = evaluateLambdaScalarResult(
            args[2],
            [
              ctx.numeric.fromNumber(rowIndex + 1),
              ctx.numeric.fromNumber(colIndex + 1),
            ],
            2,
            ErrorType.VALUE,
            ctx,
            evaluate,
          );
          if (isError(value)) return value;
          row.push(value);
        }
        values.push(row);
      }

      return createArrayValue({
        height: rows,
        width: cols,
        values,
      });
    },
  },
  {
    id: "byrow",
    canonicalName: "BYROW",
    category: "array",
    impl: (args, ctx, evaluate) => {
      if (args.length !== 2) {
        return new SpreadsheetError(ErrorType.VALUE);
      }

      const source = resolveArrayLikeResultOperand(args[0], ctx, evaluate);
      if (isError(source)) return source;

      return createAxisLambdaArrayValue(source, "row", args[1]!, ctx, evaluate);
    },
  },
  {
    id: "bycol",
    canonicalName: "BYCOL",
    category: "array",
    impl: (args, ctx, evaluate) => {
      if (args.length !== 2) {
        return new SpreadsheetError(ErrorType.VALUE);
      }

      const source = resolveArrayLikeResultOperand(args[0], ctx, evaluate);
      if (isError(source)) return source;

      return createAxisLambdaArrayValue(source, "col", args[1]!, ctx, evaluate);
    },
  },
  {
    id: "map",
    canonicalName: "MAP",
    category: "array",
    impl: (args, ctx, evaluate) => {
      if (args.length < 2) {
        return new SpreadsheetError(ErrorType.VALUE);
      }

      const lambdaArg = args[args.length - 1]!;
      const lambda = resolveLambdaDefinitionForInvocation(
        lambdaArg,
        args.length - 1,
        ErrorType.VALUE,
      );
      if (isError(lambda)) return lambda;

      const sources: ArrayLikeData[] = [];
      for (const arg of args.slice(0, -1)) {
        const source = resolveStackOperand(arg, ctx, evaluate);
        if (isError(source)) return source;
        sources.push(source);
      }

      return createMappedLambdaArrayValue(sources, lambda, ctx, evaluate);
    },
  },
  {
    id: "reduce",
    canonicalName: "REDUCE",
    category: "array",
    impl: (args, ctx, evaluate) => {
      if (args.length !== 3) {
        return new SpreadsheetError(ErrorType.VALUE);
      }

      const source = resolveStackOperand(args[1], ctx, evaluate);
      if (isError(source)) return source;

      return foldArrayWithLambda(source, args[0], args[2]!, "reduce", ctx, evaluate);
    },
  },
  {
    id: "scan",
    canonicalName: "SCAN",
    category: "array",
    impl: (args, ctx, evaluate) => {
      if (args.length !== 3) {
        return new SpreadsheetError(ErrorType.VALUE);
      }

      const source = resolveStackOperand(args[1], ctx, evaluate);
      if (isError(source)) return source;

      return foldArrayWithLambda(source, args[0], args[2]!, "scan", ctx, evaluate);
    },
  },
  {
    id: "hstack",
    canonicalName: "HSTACK",
    category: "array",
    impl: (args, ctx, evaluate) => {
      if (args.length < 1) {
        return new SpreadsheetError(ErrorType.VALUE);
      }

      const sources: ArrayLikeData[] = [];
      for (const arg of args) {
        const source = resolveStackOperand(arg, ctx, evaluate);
        if (isError(source)) return source;
        sources.push(source);
      }

      return createHStackArrayValue(sources);
    },
  },
  {
    id: "vstack",
    canonicalName: "VSTACK",
    category: "array",
    impl: (args, ctx, evaluate) => {
      if (args.length < 1) {
        return new SpreadsheetError(ErrorType.VALUE);
      }

      const sources: ArrayLikeData[] = [];
      for (const arg of args) {
        const source = resolveStackOperand(arg, ctx, evaluate);
        if (isError(source)) return source;
        sources.push(source);
      }

      return createVStackArrayValue(sources);
    },
  },
  {
    id: "take",
    canonicalName: "TAKE",
    category: "array",
    impl: (args, ctx, evaluate) => {
      if (args.length < 2 || args.length > 3) {
        return new SpreadsheetError(ErrorType.VALUE);
      }

      const source = resolveArrayLikeResultOperand(args[0], ctx, evaluate);
      if (isError(source)) return source;

      const rowCount = getCountValueArg(args[1], ctx, evaluate);
      if (isError(rowCount)) return rowCount;
      const colCount = getCountValueArg(args[2], ctx, evaluate);
      if (isError(colCount)) return colCount;
      if (rowCount === null && colCount === null) {
        return new SpreadsheetError(ErrorType.VALUE);
      }

      const rowSlice = resolveTakeSlice(source.height, rowCount);
      if (isError(rowSlice)) return rowSlice;
      const colSlice = resolveTakeSlice(source.width, colCount);
      if (isError(colSlice)) return colSlice;

      return createSlicedArrayValue(source, rowSlice, colSlice);
    },
  },
  {
    id: "drop",
    canonicalName: "DROP",
    category: "array",
    impl: (args, ctx, evaluate) => {
      if (args.length < 2 || args.length > 3) {
        return new SpreadsheetError(ErrorType.VALUE);
      }

      const source = resolveArrayLikeResultOperand(args[0], ctx, evaluate);
      if (isError(source)) return source;

      const rowCount = getCountValueArg(args[1], ctx, evaluate);
      if (isError(rowCount)) return rowCount;
      const colCount = getCountValueArg(args[2], ctx, evaluate);
      if (isError(colCount)) return colCount;
      if (rowCount === null && colCount === null) {
        return new SpreadsheetError(ErrorType.VALUE);
      }

      const rowSlice = resolveDropSlice(source.height, rowCount);
      if (isError(rowSlice)) return rowSlice;
      const colSlice = resolveDropSlice(source.width, colCount);
      if (isError(colSlice)) return colSlice;

      return createSlicedArrayValue(source, rowSlice, colSlice);
    },
  },
  {
    id: "choosecols",
    canonicalName: "CHOOSECOLS",
    category: "array",
    impl: (args, ctx, evaluate) => {
      if (args.length < 2) {
        return new SpreadsheetError(ErrorType.VALUE);
      }

      const source = resolveArrayLikeResultOperand(args[0], ctx, evaluate);
      if (isError(source)) return source;

      const colIndexes: number[] = [];
      for (const arg of args.slice(1)) {
        const rawIndex = getCountArg(evaluate(arg, ctx), ctx);
        if (isError(rawIndex)) return rawIndex;
        const colIndex = normalizeChooseIndex(rawIndex, source.width);
        if (isError(colIndex)) return colIndex;
        colIndexes.push(colIndex);
      }

      return createAxisProjectedArrayValue(source, "col", colIndexes);
    },
  },
  {
    id: "chooserows",
    canonicalName: "CHOOSEROWS",
    category: "array",
    impl: (args, ctx, evaluate) => {
      if (args.length < 2) {
        return new SpreadsheetError(ErrorType.VALUE);
      }

      const source = resolveArrayLikeResultOperand(args[0], ctx, evaluate);
      if (isError(source)) return source;

      const rowIndexes: number[] = [];
      for (const arg of args.slice(1)) {
        const value = evaluate(arg, ctx);
        if (isError(value)) return value;

        // Expand array-like selector args (range or computed array) into
        // individual row indexes, matching Excel's documented {1,3} form.
        if (isArrayLikeValue(value)) {
          const arrayData = toArrayLikeResult(value);
          for (let r = 0; r < arrayData.height; r++) {
            for (let c = 0; c < arrayData.width; c++) {
              const cell = arrayData.values[r]?.[c] ?? null;
              const rawIndex = getCountArg(cell, ctx);
              if (isError(rawIndex)) return rawIndex;
              const rowIndex = normalizeChooseIndex(rawIndex, source.height);
              if (isError(rowIndex)) return rowIndex;
              rowIndexes.push(rowIndex);
            }
          }
          continue;
        }

        const rawIndex = getCountArg(value, ctx);
        if (isError(rawIndex)) return rawIndex;
        const rowIndex = normalizeChooseIndex(rawIndex, source.height);
        if (isError(rowIndex)) return rowIndex;
        rowIndexes.push(rowIndex);
      }

      return createAxisProjectedArrayValue(source, "row", rowIndexes);
    },
  },
  {
    id: "filter",
    canonicalName: "FILTER",
    category: "array",
    impl: (args, ctx, evaluate) => {
      if (args.length < 2 || args.length > 3) {
        return new SpreadsheetError(ErrorType.VALUE);
      }

      const source = resolveArrayLikeOperand(args[0], ctx, evaluate);
      if (isError(source)) return source;

      const include = resolveFilterIncludeOperand(args[1], ctx, evaluate);
      if (isError(include)) return include;

      const axis = resolveFilterAxis(source, include);
      if (isError(axis)) return axis;

      const indexes = getFilterIndexes(include, axis, ctx);
      if (isError(indexes)) return indexes;

      if (indexes.length === 0) {
        return args[2]
          ? evaluate(args[2], ctx)
          : new SpreadsheetError(ErrorType.CALC);
      }

      return createAxisProjectedArrayValue(source, axis, indexes);
    },
  },
  {
    id: "sort",
    canonicalName: "SORT",
    category: "array",
    impl: (args, ctx, evaluate) => {
      if (args.length < 1 || args.length > 4) {
        return new SpreadsheetError(ErrorType.VALUE);
      }

      const source = resolveArrayLikeOperand(args[0], ctx, evaluate);
      if (isError(source)) return source;

      const byCol = getLogicalValueArg(args[3], ctx, evaluate, false);
      if (isError(byCol)) return byCol;

      const sortIndex = getSortIndexArg(
        args[1],
        byCol ? source.height : source.width,
        ctx,
        evaluate,
      );
      if (isError(sortIndex)) return sortIndex;

      const sortOrder = getSortOrderArg(args[2], ctx, evaluate);
      if (isError(sortOrder)) return sortOrder;

      const sortValues = byCol
        ? source.values[sortIndex - 1]?.slice(0, source.width) ?? []
        : source.values.map((row) => row[sortIndex - 1] ?? null);
      const orderedIndexes = sortIndexes(
        byCol ? source.width : source.height,
        [{ values: sortValues, order: sortOrder }],
        ctx,
      );

      return createAxisProjectedArrayValue(source, byCol ? "col" : "row", orderedIndexes);
    },
  },
  {
    id: "sortby",
    canonicalName: "SORTBY",
    category: "array",
    impl: (args, ctx, evaluate) => {
      if (args.length < 2) {
        return new SpreadsheetError(ErrorType.VALUE);
      }

      const source = resolveArrayLikeOperand(args[0], ctx, evaluate);
      if (isError(source)) return source;

      const criteria: Array<{ values: CellValue[]; order: SortOrder }> = [];
      let axis: SortAxis | null = null;
      let argIndex = 1;

      while (argIndex < args.length) {
        const byArray = resolveArrayLikeOperand(args[argIndex], ctx, evaluate);
        if (isError(byArray)) return byArray;

        const vector = resolveSortByVector(source, byArray, axis);
        if (isError(vector)) return vector;
        axis = vector.axis;
        argIndex += 1;

        let sortOrder: SortOrder = 1;
        if (argIndex < args.length) {
          const maybeNextByArray = tryResolveSortByVector(
            args[argIndex],
            source,
            axis,
            ctx,
            evaluate,
          );
          if (!maybeNextByArray) {
            const nextSortOrder = getSortOrderArg(args[argIndex], ctx, evaluate);
            if (isError(nextSortOrder)) return nextSortOrder;
            sortOrder = nextSortOrder;
            argIndex += 1;
          }
        }

        criteria.push({
          values: vector.values,
          order: sortOrder,
        });
      }

      if (!axis) return new SpreadsheetError(ErrorType.VALUE);

      const orderedIndexes = sortIndexes(
        axis === "row" ? source.height : source.width,
        criteria,
        ctx,
      );

      return createAxisProjectedArrayValue(source, axis, orderedIndexes);
    },
  },
  {
    id: "unique",
    canonicalName: "UNIQUE",
    category: "array",
    impl: (args, ctx, evaluate) => {
      if (args.length < 1 || args.length > 3) {
        return new SpreadsheetError(ErrorType.VALUE);
      }

      const source = resolveArrayLikeOperand(args[0], ctx, evaluate);
      if (isError(source)) return source;

      const byCol = getLogicalValueArg(args[1], ctx, evaluate, false);
      if (isError(byCol)) return byCol;

      const exactlyOnce = getLogicalValueArg(args[2], ctx, evaluate, false);
      if (isError(exactlyOnce)) return exactlyOnce;

      const uniqueIndexes = getUniqueIndexes(
        source,
        byCol ? "col" : "row",
        exactlyOnce,
        ctx,
      );
      if (isError(uniqueIndexes)) return uniqueIndexes;

      return createAxisProjectedArrayValue(source, byCol ? "col" : "row", uniqueIndexes);
    },
  },
  {
    id: "match",
    canonicalName: "MATCH",
    category: "lookup",
    localizedNames: {
      en: ["MATCH"],
      fr: ["EQUIV"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length < 2 || args.length > 3) {
        return new SpreadsheetError(ErrorType.VALUE);
      }

      const vector = getLookupVectorOperand(args[1], ctx, evaluate);
      if (isError(vector)) return vector;

      const lookupValue = evaluate(args[0], ctx);
      const modeValue = isMissingArg(args[2]) ? ctx.numeric.fromNumber(1) : evaluate(args[2], ctx);
      return liftLookupIndexResult(
        [lookupValue, modeValue],
        vector,
        ctx,
        (([, modeCell], innerCtx) => {
          const mode = getScalarMatchMode(modeCell ?? null, innerCtx);
          if (isError(mode)) return mode;
          return { kind: "match", mode };
        }),
      );
    },
  },
  defineCollectedVectorizedFormulaFunction<LookupTableState, EvalContext>(
    {
      id: "vlookup",
      canonicalName: "VLOOKUP",
      category: "lookup",
      localizedNames: {
        en: ["VLOOKUP"],
        fr: ["RECHERCHEV"],
      },
      parameters: [
        { kind: "scalar" },
        { kind: "count" },
        { kind: "scalar", optional: true, defaultValue: true },
      ],
    },
    (args, ctx, evaluate) => {
      if (args.length < 3 || args.length > 4) {
        return new SpreadsheetError(ErrorType.VALUE);
      }

      const table = resolveArrayLikeOperand(args[1], ctx, evaluate);
      if (isError(table)) return table;

      return {
        collected: {
          table,
          vector: table.values.map((row) => row[0] ?? null),
        },
        liftedArgs: [args[0], args[2], ...(args[3] ? [args[3]] : [])],
      };
    },
    ({ table, vector }, [lookupValue, colIndexValue, approximateValue], ctx) => {
      const colIndex = colIndexValue as number;
      if (colIndex < 1) return new SpreadsheetError(ErrorType.VALUE);
      if (colIndex > table.width) return new SpreadsheetError(ErrorType.REF);

      const approximate = isApproximateLookupValue(approximateValue as CellValue, ctx);
      const matchIndex = resolveLookupIndex(
        lookupValue as CellValue,
        vector,
        { kind: "match", mode: approximate ? 1 : 0 },
        ctx,
      );
      if (isError(matchIndex)) return matchIndex;

      return table.values[matchIndex]?.[colIndex - 1] ?? null;
    },
  ),
  defineCollectedVectorizedFormulaFunction<LookupTableState, EvalContext>(
    {
      id: "hlookup",
      canonicalName: "HLOOKUP",
      category: "lookup",
      localizedNames: {
        en: ["HLOOKUP"],
        fr: ["RECHERCHEH"],
      },
      parameters: [
        { kind: "scalar" },
        { kind: "count" },
        { kind: "scalar", optional: true, defaultValue: true },
      ],
    },
    (args, ctx, evaluate) => {
      if (args.length < 3 || args.length > 4) {
        return new SpreadsheetError(ErrorType.VALUE);
      }

      const table = resolveArrayLikeOperand(args[1], ctx, evaluate);
      if (isError(table)) return table;

      return {
        collected: {
          table,
          vector: table.values[0] ?? [],
        },
        liftedArgs: [args[0], args[2], ...(args[3] ? [args[3]] : [])],
      };
    },
    ({ table, vector }, [lookupValue, rowIndexValue, approximateValue], ctx) => {
      const rowIndex = rowIndexValue as number;
      if (rowIndex < 1) return new SpreadsheetError(ErrorType.VALUE);
      if (rowIndex > table.height) return new SpreadsheetError(ErrorType.REF);

      const approximate = isApproximateLookupValue(approximateValue as CellValue, ctx);
      const matchIndex = resolveLookupIndex(
        lookupValue as CellValue,
        vector,
        { kind: "match", mode: approximate ? 1 : 0 },
        ctx,
      );
      if (isError(matchIndex)) return matchIndex;

      return table.values[rowIndex - 1]?.[matchIndex] ?? null;
    },
  ),
  {
    id: "xmatch",
    canonicalName: "XMATCH",
    category: "lookup",
    localizedNames: {
      en: ["XMATCH"],
      fr: ["EQUIVX"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length < 2 || args.length > 4) {
        return new SpreadsheetError(ErrorType.VALUE);
      }

      const vector = getLookupVectorOperand(args[1], ctx, evaluate);
      if (isError(vector)) return vector;

      const lookupValue = evaluate(args[0], ctx);
      const matchModeValue = isMissingArg(args[2]) ? ctx.numeric.fromNumber(0) : evaluate(args[2], ctx);
      const searchModeValue = isMissingArg(args[3]) ? ctx.numeric.fromNumber(1) : evaluate(args[3], ctx);
      return liftLookupIndexResult(
        [lookupValue, matchModeValue, searchModeValue],
        vector,
        ctx,
        (([, matchModeCell, searchModeCell], innerCtx) => {
          const matchMode = getScalarXMatchMode(matchModeCell ?? null, innerCtx);
          if (isError(matchMode)) return matchMode;
          const searchMode = getScalarSearchMode(searchModeCell ?? null, innerCtx);
          if (isError(searchMode)) return searchMode;
          return { kind: "xmatch", matchMode, searchMode };
        }),
      );
    },
  },
  defineVectorizedFormulaFunction<EvalContext>(
    {
      id: "address",
      canonicalName: "ADDRESS",
      category: "lookup",
      localizedNames: {
        en: ["ADDRESS"],
        fr: ["ADRESSE"],
      },
      parameters: [
        { kind: "count" },
        { kind: "count" },
        { kind: "count", optional: true, defaultValue: 1 },
        { kind: "scalar", optional: true, defaultValue: true },
        { kind: "scalar", optional: true },
      ],
    },
    ([rowNumValue, colNumValue, absNumValue, a1StyleValue, sheetValue], ctx) => {
      const rowNum = rowNumValue as number;
      if (rowNum <= 0) return new SpreadsheetError(ErrorType.VALUE);

      const colNum = colNumValue as number;
      if (colNum <= 0) return new SpreadsheetError(ErrorType.VALUE);

      const absNum = absNumValue as number;
      if (absNum < 1 || absNum > 4) return new SpreadsheetError(ErrorType.VALUE);

      return buildAddressResult(
        rowNum,
        colNum,
        absNum,
        isTruthyCellValue(a1StyleValue as CellValue, ctx.numeric),
        sheetValue === null ? "" : getAddressSheetPrefix(sheetValue as CellValue),
      );
    },
  ),
  {
    id: "munit",
    canonicalName: "MUNIT",
    category: "array",
    localizedNames: {
      en: ["MUNIT"],
      fr: ["MUNIT"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) {
        return new SpreadsheetError(ErrorType.VALUE);
      }

      const dim = getCountArg(evaluate(args[0], ctx), ctx);
      if (isError(dim)) return dim;
      if (dim <= 0) return new SpreadsheetError(ErrorType.VALUE);

      const values: CellValue[][] = [];
      for (let rowIndex = 0; rowIndex < dim; rowIndex += 1) {
        const row: CellValue[] = [];
        for (let colIndex = 0; colIndex < dim; colIndex += 1) {
          row.push(ctx.numeric.fromNumber(rowIndex === colIndex ? 1 : 0));
        }
        values.push(row);
      }

      return createArrayValue({
        height: dim,
        width: dim,
        values,
      });
    },
  },
  {
    id: "trimrange",
    canonicalName: "TRIMRANGE",
    category: "array",
    localizedNames: {
      en: ["TRIMRANGE"],
      fr: ["TRIMRANGE"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length < 1 || args.length > 3) {
        return new SpreadsheetError(ErrorType.VALUE);
      }

      const source = resolveArrayLikeResultOperand(args[0], ctx, evaluate);
      if (isError(source)) return source;

      const trimRows = getTrimModeArg(args[1], ctx, evaluate);
      if (isError(trimRows)) return trimRows;
      const trimCols = getTrimModeArg(args[2], ctx, evaluate);
      if (isError(trimCols)) return trimCols;

      const data = toArrayLikeResult(source);

      // Trim leading and trailing blank-only rows and columns.
      // "Blank" = null (not empty string "").
      function isRowBlank(rowIndex: number): boolean {
        const row = data.values[rowIndex];
        if (!row) return true;
        for (let c = 0; c < data.width; c++) {
          const v = row[c] ?? null;
          if (v !== null) return false;
        }
        return true;
      }

      function isColBlank(colIndex: number): boolean {
        for (let r = 0; r < data.height; r++) {
          const v = (data.values[r]?.[colIndex]) ?? null;
          if (v !== null) return false;
        }
        return true;
      }

      let hasNonBlankCell = false;
      for (let rowIndex = 0; rowIndex < data.height && !hasNonBlankCell; rowIndex += 1) {
        for (let colIndex = 0; colIndex < data.width; colIndex += 1) {
          const value = data.values[rowIndex]?.[colIndex] ?? null;
          if (value !== null) {
            hasNonBlankCell = true;
            break;
          }
        }
      }
      if (!hasNonBlankCell) return new SpreadsheetError(ErrorType.REF);

      let firstRow = 0;
      let lastRow = data.height - 1;
      if (trimRows === 1 || trimRows === 3) {
        while (firstRow <= lastRow && isRowBlank(firstRow)) firstRow++;
      }
      if (trimRows === 2 || trimRows === 3) {
        while (lastRow >= firstRow && isRowBlank(lastRow)) lastRow--;
      }

      let firstCol = 0;
      let lastCol = data.width - 1;
      if (trimCols === 1 || trimCols === 3) {
        while (firstCol <= lastCol && isColBlank(firstCol)) firstCol++;
      }
      if (trimCols === 2 || trimCols === 3) {
        while (lastCol >= firstCol && isColBlank(lastCol)) lastCol--;
      }

      const newHeight = lastRow - firstRow + 1;
      const newWidth = lastCol - firstCol + 1;

      if (isReferenceValue(source)) {
        return createReferenceValue({
          sheet: source.sheet,
          startRow: source.startRow + firstRow,
          startCol: source.startCol + firstCol,
          height: newHeight,
          width: newWidth,
          values: data.values
            .slice(firstRow, lastRow + 1)
            .map((row) => row.slice(firstCol, lastCol + 1)),
        });
      }

      return createArrayValue({
        height: newHeight,
        width: newWidth,
        values: data.values
          .slice(firstRow, lastRow + 1)
          .map((row) => row.slice(firstCol, lastCol + 1)),
      });
    },
  },
  {
    id: "xlookup",
    canonicalName: "XLOOKUP",
    category: "lookup",
    localizedNames: {
      en: ["XLOOKUP"],
      fr: ["RECHERCHEX"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length < 3 || args.length > 6) {
        return new SpreadsheetError(ErrorType.VALUE);
      }

      const lookupArray = resolveArrayLikeOperand(args[1], ctx, evaluate);
      if (isError(lookupArray)) return lookupArray;
      const lookupVector = getLookupVectorInfo(lookupArray);
      if (isError(lookupVector)) return lookupVector;

      const returnArray = resolveArrayLikeResultOperand(args[2], ctx, evaluate);
      if (isError(returnArray)) return returnArray;

      const matchMode = getXMatchMode(args[4], ctx, evaluate);
      if (isError(matchMode)) return matchMode;

      const searchMode = getSearchMode(args[5], ctx, evaluate);
      if (isError(searchMode)) return searchMode;

      // An omitted first argument (e.g. =XLOOKUP(,A1:A3,B1:B3)) is documented
      // by MS as a blank-cell lookup: it matches cells that are themselves blank.
      const lookupValue: FormulaResult = (args[0] && args[0].type === "omitted")
        ? null
        : evaluate(args[0], ctx);
      const matchIndex = resolveLookupIndex(
        lookupValue,
        lookupVector.values,
        { kind: "xmatch", matchMode, searchMode },
        ctx,
      );
      if (isError(matchIndex)) {
        if (matchIndex.type === ErrorType.NA && args[3]) {
          return evaluate(args[3], ctx);
        }
        return matchIndex;
      }

      return resolveXLookupReturnValue(
        returnArray,
        lookupVector.lookupAxis,
        lookupVector.values.length,
        matchIndex,
      );
    },
  },
];
