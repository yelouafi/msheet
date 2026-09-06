import type { ASTNode } from "@msheet/formula/ast";
import type { CellValue } from "@msheet/core/types";
import type { FormulaFunctionDefinition } from "@msheet/formula/function-definition";
import type { EvalContext } from "@msheet/formula/eval-context";
import { SpreadsheetError, ErrorType, isError } from "@msheet/core/errors";
import { isNumericValue, numberBackend, type NumericValue } from "@msheet/core/numeric";
import { coerceToNumeric } from "@msheet/formula/coercion";
import { getCountArg } from "@msheet/formula/function-groups/shared";
import {
  type ArrayLikeData,
  type ArrayLikeResultData,
  type ReferenceData,
  getCountValueArg,
  getLogicalValueArg,
  getPositiveCountValueArg,
  resolveArrayLikeOperand,
  resolveArrayLikeResultOperand,
  resolveReferenceData,
  sliceArrayLikeValue,
} from "@msheet/formula/grid-runtime";
import {
  createArrayValue,
  createReferenceValue,
  getArrayLikeScalarValue,
  isArrayLikeValue,
  isReferenceValue,
  toArrayLikeResult,
  type FormulaResult,
} from "@msheet/formula/reference-value";
import {
  createLambdaInvoker,
  extractLambdaDefinition,
  invokeLambda,
  type FormulaLambdaDefinition,
} from "@msheet/formula/lambda";
import {
  isBlankValue,
  toLookupNumber,
} from "@msheet/formula/value-ordering";

type ArrayLikeProjectionSource = ArrayLikeData | ArrayLikeResultData;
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
  ctx: EvalContext,
  options: {
    preserveReference?: boolean;
  } = {},
): FormulaResult {
  ctx.resources?.reserveArray?.(rowIndexes.length, colIndexes.length);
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
  ctx: EvalContext,
): FormulaResult {
  return projectArrayLikeValue(
    source,
    createSelectionIndexes(rowSlice.start, rowSlice.count),
    createSelectionIndexes(colSlice.start, colSlice.count),
    ctx,
  );
}

function createProjectedArrayValue(
  source: ArrayLikeProjectionSource,
  rowIndexes: readonly number[],
  colIndexes: readonly number[],
  ctx: EvalContext,
  options: {
    preserveReference?: boolean;
  } = {},
): FormulaResult {
  return projectArrayLikeValue(source, rowIndexes, colIndexes, ctx, options);
}

function createAxisProjectedArrayValue(
  source: ArrayLikeProjectionSource,
  axis: SortAxis,
  indexes: readonly number[],
  ctx: EvalContext,
  options: {
    preserveReference?: boolean;
  } = {},
): FormulaResult {
  return createProjectedArrayValue(
    source,
    axis === "row" ? indexes : createSequentialIndexes(source.height),
    axis === "col" ? indexes : createSequentialIndexes(source.width),
    ctx,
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
  ctx.resources?.reserveArray?.(rows, columns);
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

  ctx.resources?.reserveArray?.(rows, columns);
  const random = ctx.random ?? Math.random;
  const values: CellValue[][] = [];
  for (let rowIndex = 0; rowIndex < rows; rowIndex += 1) {
    const row: CellValue[] = [];
    for (let colIndex = 0; colIndex < columns; colIndex += 1) {
      const nextValue = wholeNumber
        ? integerMin + Math.floor(random() * ((integerMax - integerMin) + 1))
        : minValue + (random() * (maxValue - minValue));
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
  ctx: EvalContext,
): FormulaResult | SpreadsheetError {
  if (rows < source.height || columns < source.width) {
    return new SpreadsheetError(ErrorType.VALUE);
  }

  ctx.resources?.reserveArray?.(rows, columns);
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

function createTransposedArrayValue(source: ArrayLikeData, ctx: EvalContext): FormulaResult {
  ctx.resources?.reserveArray?.(source.width, source.height);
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

function materializeFlattenValue(value: CellValue, ignoreMode: FlattenIgnoreMode, ctx: EvalContext): CellValue {
  if (isBlankValue(value) && ignoreMode !== 1 && ignoreMode !== 3) {
    return ctx.numeric.fromNumber(0);
  }
  return value;
}

function createFlattenedArrayValue(
  source: ArrayLikeData,
  orientation: SortAxis,
  ignoreMode: FlattenIgnoreMode,
  scanByColumn: boolean,
  ctx: EvalContext,
): FormulaResult {
  let count = source.height * source.width;
  if (ignoreMode !== 0) {
    count = 0;
    for (let row = 0; row < source.height; row += 1) {
      for (let col = 0; col < source.width; col += 1) {
        ctx.resources?.step?.();
        if (!shouldIgnoreFlattenedValue(source.values[row]?.[col] ?? null, ignoreMode)) count += 1;
      }
    }
  }
  if (count === 0) return new SpreadsheetError(ErrorType.CALC);
  ctx.resources?.reserveArray?.(1, count);
  const flattened: CellValue[] = [];

  if (scanByColumn) {
    for (let colIndex = 0; colIndex < source.width; colIndex += 1) {
      for (let rowIndex = 0; rowIndex < source.height; rowIndex += 1) {
        const value = source.values[rowIndex]?.[colIndex] ?? null;
        if (shouldIgnoreFlattenedValue(value, ignoreMode)) continue;
        flattened.push(materializeFlattenValue(value, ignoreMode, ctx));
      }
    }
  } else {
    for (let rowIndex = 0; rowIndex < source.height; rowIndex += 1) {
      for (let colIndex = 0; colIndex < source.width; colIndex += 1) {
        const value = source.values[rowIndex]?.[colIndex] ?? null;
        if (shouldIgnoreFlattenedValue(value, ignoreMode)) continue;
        flattened.push(materializeFlattenValue(value, ignoreMode, ctx));
      }
    }
  }

  if (flattened.length === 0) {
    return new SpreadsheetError(ErrorType.CALC);
  }

  if (orientation === "col") ctx.resources?.reserveArray?.(count, 1);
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

function getWrapVectorValues(source: ArrayLikeData, ctx: EvalContext): CellValue[] | SpreadsheetError {
  if (source.height === 1) {
    ctx.resources?.reserveArray?.(1, source.width);
    return source.values[0]?.slice(0, source.width) ?? [];
  }
  if (source.width === 1) {
    ctx.resources?.reserveArray?.(source.height, 1);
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
  ctx: EvalContext,
): FormulaResult {
  const height = orientation === "row"
    ? Math.ceil(vector.length / wrapCount)
    : Math.min(wrapCount, vector.length);
  const width = orientation === "row"
    ? Math.min(wrapCount, vector.length)
    : Math.ceil(vector.length / wrapCount);

  ctx.resources?.reserveArray?.(height, width);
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
  ctx.resources?.reserveArray?.(axis === "row" ? itemCount : 1, axis === "row" ? 1 : itemCount);
  const scalarValues: CellValue[] = [];

  for (let index = 0; index < itemCount; index += 1) {
    ctx.resources?.reserveArray?.(axis === "row" ? 1 : source.height, axis === "row" ? source.width : 1);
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
  ctx.resources?.reserveArray?.(shape.height, shape.width);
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

  if (mode === "scan") ctx.resources?.reserveArray?.(source.height, source.width);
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

function createHStackArrayValue(sources: ArrayLikeData[], ctx: EvalContext): FormulaResult {
  const height = Math.max(...sources.map((source) => source.height));
  const width = sources.reduce((sum, source) => sum + source.width, 0);
  ctx.resources?.reserveArray?.(height, width);
  const values: CellValue[][] = [];

  for (let rowIndex = 0; rowIndex < height; rowIndex += 1) {
    const row: CellValue[] = [];

    for (const source of sources) {
      for (let colIndex = 0; colIndex < source.width; colIndex += 1) {
        if (rowIndex < source.height) {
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

function createVStackArrayValue(sources: ArrayLikeData[], ctx: EvalContext): FormulaResult {
  const height = sources.reduce((sum, source) => sum + source.height, 0);
  const width = Math.max(...sources.map((source) => source.width));
  ctx.resources?.reserveArray?.(height, width);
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

export const ARRAY_FUNCTIONS: FormulaFunctionDefinition[] = [
  {
    id: "randarray",
    canonicalName: "RANDARRAY",
    category: "array",
    volatile: true,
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
        ctx,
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

      return createTransposedArrayValue(source, ctx);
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

      return createFlattenedArrayValue(source, "col", ignoreMode, scanByColumn, ctx);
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

      return createFlattenedArrayValue(source, "row", ignoreMode, scanByColumn, ctx);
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

      const vector = getWrapVectorValues(source, ctx);
      if (isError(vector)) return vector;

      const wrapCount = getPositiveWrapCountArg(args[1], ctx, evaluate);
      if (isError(wrapCount)) return wrapCount;

      const padWith = resolveWrapPadValue(args[2], ctx, evaluate);
      return createWrappedArrayValue(vector, wrapCount, "row", padWith, ctx);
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

      const vector = getWrapVectorValues(source, ctx);
      if (isError(vector)) return vector;

      const wrapCount = getPositiveWrapCountArg(args[1], ctx, evaluate);
      if (isError(wrapCount)) return wrapCount;

      const padWith = resolveWrapPadValue(args[2], ctx, evaluate);
      return createWrappedArrayValue(vector, wrapCount, "col", padWith, ctx);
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

      ctx.resources?.reserveArray?.(rows, cols);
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

      return createHStackArrayValue(sources, ctx);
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

      return createVStackArrayValue(sources, ctx);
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

      return createSlicedArrayValue(source, rowSlice, colSlice, ctx);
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

      return createSlicedArrayValue(source, rowSlice, colSlice, ctx);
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

      return createAxisProjectedArrayValue(source, "col", colIndexes, ctx);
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

        if (isArrayLikeValue(value)) {
          const arrayData = toArrayLikeResult(value);
          for (let r = 0; r < arrayData.height; r += 1) {
            for (let c = 0; c < arrayData.width; c += 1) {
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

      return createAxisProjectedArrayValue(source, "row", rowIndexes, ctx);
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

      return createAxisProjectedArrayValue(source, axis, indexes, ctx);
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

      return createAxisProjectedArrayValue(source, byCol ? "col" : "row", orderedIndexes, ctx);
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

      return createAxisProjectedArrayValue(source, axis, orderedIndexes, ctx);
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

      return createAxisProjectedArrayValue(source, byCol ? "col" : "row", uniqueIndexes, ctx);
    },
  },
  {
    id: "munit",
    canonicalName: "MUNIT",
    category: "array",
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) {
        return new SpreadsheetError(ErrorType.VALUE);
      }

      const dim = getCountArg(evaluate(args[0], ctx), ctx);
      if (isError(dim)) return dim;
      if (dim <= 0) return new SpreadsheetError(ErrorType.VALUE);

      ctx.resources?.reserveArray?.(dim, dim);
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

      function isRowBlank(rowIndex: number): boolean {
        const row = data.values[rowIndex];
        if (!row) return true;
        for (let c = 0; c < data.width; c += 1) {
          const v = row[c] ?? null;
          if (v !== null) return false;
        }
        return true;
      }

      function isColBlank(colIndex: number): boolean {
        for (let r = 0; r < data.height; r += 1) {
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
        while (firstRow <= lastRow && isRowBlank(firstRow)) firstRow += 1;
      }
      if (trimRows === 2 || trimRows === 3) {
        while (lastRow >= firstRow && isRowBlank(lastRow)) lastRow -= 1;
      }

      let firstCol = 0;
      let lastCol = data.width - 1;
      if (trimCols === 1 || trimCols === 3) {
        while (firstCol <= lastCol && isColBlank(firstCol)) firstCol += 1;
      }
      if (trimCols === 2 || trimCols === 3) {
        while (lastCol >= firstCol && isColBlank(lastCol)) lastCol -= 1;
      }

      const newHeight = lastRow - firstRow + 1;
      const newWidth = lastCol - firstCol + 1;
      ctx.resources?.reserveArray?.(newHeight, newWidth);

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
];
