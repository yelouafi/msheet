import {HYPERLINK_FUNCTION} from "./hyperlink";
import {isCellCoordinate} from "@msheet/core/cell-address";
import type { CellValue } from "@msheet/core/types";
import type { ASTNode } from "@msheet/formula/ast";
import type { EvalContext } from "@msheet/formula/eval-context";
import type { FormulaFunctionDefinition } from "@msheet/formula/function-definition";
import { ErrorType, SpreadsheetError, isError } from "@msheet/core/errors";
import { coerceScalarToLogical, coerceScalarToText } from "@msheet/formula/coercion";
import { defineVectorizedFormulaFunction } from "@msheet/formula/function-runner";
import { getCountArg } from "@msheet/formula/function-groups/shared";
import {
  ArrayLikeResultData,
  buildAddressResult,
  getAddressSheetPrefix,
  getCurrentCellIndex,
  getLogicalValueArg,
  getPositiveCountValueArg,
  getPositiveIndexArg,
  resolveArrayLikeOperand,
  resolveArrayLikeResultOperand,
  resolveIndirectReference,
  resolveReferenceData,
  resolveReferenceOperand,
  sliceArrayLikeValue,
} from "@msheet/formula/grid-runtime";
import {
  createArrayValue,
  createReferenceValue,
  getArrayLikeScalarValue,
  isArrayValue,
  isArrayLikeValue,
  isReferenceValue,
  type FormulaArrayValue,
  type FormulaReferenceValue,
  type FormulaResult,
} from "@msheet/formula/reference-value";

type EvaluateFn = (node: ASTNode, ctx: EvalContext) => FormulaResult;
type ChooseIndexValue = FormulaArrayValue | FormulaReferenceValue;

interface ChooseResultBlock {
  height: number;
  width: number;
  values: CellValue[][];
}

function getChooseIndex(
  value: FormulaResult,
  choiceCount: number,
  ctx: EvalContext,
): number | SpreadsheetError {
  const index = getCountArg(value, ctx);
  if (isError(index)) return index;
  if (index < 1 || index > choiceCount) return new SpreadsheetError(ErrorType.VALUE);
  return index;
}

function evaluateChooseChoice(
  arg: ASTNode,
  ctx: EvalContext,
  evaluate: EvaluateFn,
): FormulaResult {
  const ref = resolveReferenceData(arg, ctx);
  return isError(ref) ? evaluate(arg, ctx) : ref;
}

function toChooseResultBlock(result: FormulaResult): ChooseResultBlock {
  if (isArrayLikeValue(result)) {
    return {
      height: result.height,
      width: result.width,
      values: result.values,
    };
  }
  return {
    height: 1,
    width: 1,
    values: [[result]],
  };
}

function createErrorBlock(
  height: number,
  width: number,
  error: SpreadsheetError,
): ChooseResultBlock {
  return {
    height,
    width,
    values: Array.from({ length: height }, () =>
      Array.from({ length: width }, () => error),
    ),
  };
}

function chooseWithArrayIndex(
  indexValue: ChooseIndexValue,
  args: ASTNode[],
  ctx: EvalContext,
  evaluate: EvaluateFn,
): FormulaResult {
  const choiceCount = args.length - 1;
  const selected = new Map<number, FormulaResult>();
  const blocks: Array<Array<ChooseResultBlock | SpreadsheetError>> = [];
  let blockHeight = 1;
  let blockWidth = 1;
  let hasBlockShape = false;

  for (let row = 0; row < indexValue.height; row += 1) {
    const outputRow: Array<ChooseResultBlock | SpreadsheetError> = [];
    for (let col = 0; col < indexValue.width; col += 1) {
      const index = getChooseIndex(indexValue.values[row]?.[col] ?? null, choiceCount, ctx);
      if (isError(index)) {
        outputRow.push(index);
        continue;
      }

      let result = selected.get(index);
      if (result === undefined) {
        result = evaluateChooseChoice(args[index], ctx, evaluate);
        selected.set(index, result);
      }

      if (isError(result)) {
        outputRow.push(result);
        continue;
      }

      const block = toChooseResultBlock(result);
      if (!hasBlockShape) {
        blockHeight = block.height;
        blockWidth = block.width;
        hasBlockShape = true;
      } else if (block.height !== blockHeight || block.width !== blockWidth) {
        return new SpreadsheetError(ErrorType.VALUE);
      }
      outputRow.push(block);
    }
    blocks.push(outputRow);
  }

  return createArrayValue({
    height: indexValue.height * blockHeight,
    width: indexValue.width * blockWidth,
    values: blocks.flatMap((rowBlocks) =>
      Array.from({ length: blockHeight }, (_, blockRow) =>
        rowBlocks.flatMap((blockOrError) => {
          const block = isError(blockOrError)
            ? createErrorBlock(blockHeight, blockWidth, blockOrError)
            : blockOrError;
          return block.values[blockRow] ?? [];
        }),
      ),
    ),
  });
}

export const REFERENCE_FUNCTIONS: FormulaFunctionDefinition[] = [
  HYPERLINK_FUNCTION,
  {
    id: "choose",
    canonicalName: "CHOOSE",
    category: "reference",
    impl: (args, ctx, evaluate) => {
      if (args.length < 2) return new SpreadsheetError(ErrorType.VALUE);
      const indexValue = evaluate(args[0], ctx);
      if (isError(indexValue)) return indexValue;
      if (isArrayValue(indexValue) || isReferenceValue(indexValue)) {
        return chooseWithArrayIndex(indexValue, args, ctx, evaluate);
      }

      const index = getChooseIndex(indexValue, args.length - 1, ctx);
      if (isError(index)) return index;
      return evaluateChooseChoice(args[index], ctx, evaluate);
    },
  },
  {
    id: "row",
    canonicalName: "ROW",
    category: "reference",
    impl: (args, ctx, evaluate) => {
      if (args.length > 1) return new SpreadsheetError(ErrorType.VALUE);
      if (args.length === 0) {
        const row = getCurrentCellIndex(ctx, "row");
        return isError(row) ? row : ctx.numeric.fromNumber(row + 1);
      }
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
    category: "reference",
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const ref = resolveArrayLikeOperand(args[0], ctx, evaluate);
      return isError(ref) ? ref : ctx.numeric.fromNumber(ref.height);
    },
  },
  {
    id: "column",
    canonicalName: "COLUMN",
    category: "reference",
    impl: (args, ctx, evaluate) => {
      if (args.length > 1) return new SpreadsheetError(ErrorType.VALUE);
      if (args.length === 0) {
        const col = getCurrentCellIndex(ctx, "col");
        return isError(col) ? col : ctx.numeric.fromNumber(col + 1);
      }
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
    category: "reference",
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const ref = resolveArrayLikeOperand(args[0], ctx, evaluate);
      return isError(ref) ? ref : ctx.numeric.fromNumber(ref.width);
    },
  },
  {
    id: "offset",
    canonicalName: "OFFSET",
    category: "reference",
    volatile: true,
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
        !isCellCoordinate(startRow, startCol)
        || !isCellCoordinate(endRow, endCol)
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
    category: "reference",
    volatile: true,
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
      const refText = coerceScalarToText(refTextScalar, ctx.numeric).trim();

      const a1Style = getLogicalValueArg(args[1], ctx, evaluate, true);
      if (isError(a1Style)) return a1Style;
      return resolveIndirectReference(refText, ctx, a1Style);
    },
  },
  {
    id: "index",
    canonicalName: "INDEX",
    category: "reference",
    impl: (args, ctx, evaluate) => {
      if (args.length < 2 || args.length > 3) {
        return new SpreadsheetError(ErrorType.VALUE);
      }

      const sourceRef = resolveReferenceData(args[0], ctx);
      const source: ArrayLikeResultData | SpreadsheetError = !isError(sourceRef)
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
      if (isReferenceValue(cellSlice)) {
        return cellSlice as unknown as CellValue;
      }
      if (isArrayLikeValue(cellSlice)) {
        return cellSlice.values[0]?.[0] ?? null;
      }
      return cellSlice;
    },
  },
  defineVectorizedFormulaFunction<EvalContext>(
    {
      id: "address",
      canonicalName: "ADDRESS",
      category: "reference",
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

      const a1Style = coerceScalarToLogical(a1StyleValue as CellValue);
      if (isError(a1Style)) return a1Style;
      return buildAddressResult(
        rowNum,
        colNum,
        absNum,
        a1Style,
        sheetValue === null ? "" : getAddressSheetPrefix(coerceScalarToText(sheetValue as CellValue, ctx.numeric)),
      );
    },
  ),
];
