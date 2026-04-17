import type { ASTNode } from "./ast";
import type { CellValue } from "../core/types";
import { SpreadsheetError, ErrorType, isError } from "../core/errors";
import { getFunctionDefinition } from "./functions";
import {
  coerceToNumeric,
  coerceToText,
} from "./coercion";
import type { NumericBackend } from "../numeric";
import type { DateOrderPreference } from "../temporal";
import {
  createArrayValue,
  createReferenceValue,
  isArrayLikeValue,
  toArrayLikeResult,
  type FormulaResult,
} from "./reference-value";

export interface EvalContext {
  getCellValue(sheet: string, row: number, col: number): CellValue;
  getRangeValues(sheet: string, startRow: number, startCol: number, endRow: number, endCol: number): CellValue[][];
  getCellInput?(sheet: string, row: number, col: number): string | null;
  currentSheet: string;
  currentCell?: {
    row: number;
    col: number;
  };
  numeric: NumericBackend;
  locale?: string;
  dateOrderPreference?: DateOrderPreference;
  decimalSeparator?: string;
  thousandsSeparator?: string;
  now?: Date;
  names?: Record<string, FormulaResult>;
}

export function evaluate(node: ASTNode, ctx: EvalContext): FormulaResult {
  try {
    switch (node.type) {
      case "number":
        return ctx.numeric.parseFormulaLiteral(node.literal)
          ?? new SpreadsheetError(ErrorType.VALUE);

      case "string":
        return node.value;

      case "boolean":
        return node.value;

      case "error":
        return new SpreadsheetError(node.errorType);

      case "omitted":
        return new SpreadsheetError(ErrorType.VALUE);

      case "name":
        return ctx.names?.[node.name.trim().toUpperCase()]
          ?? new SpreadsheetError(ErrorType.NAME, `Unknown name: ${node.name}`);

      case "cellRef": {
        const sheet = node.ref.sheet ?? ctx.currentSheet;
        return ctx.getCellValue(sheet, node.ref.row, node.ref.col);
      }

      case "range":
      {
        const sheet = node.start.sheet ?? node.end.sheet ?? ctx.currentSheet;
        const startRow = Math.min(node.start.row, node.end.row);
        const endRow = Math.max(node.start.row, node.end.row);
        const startCol = Math.min(node.start.col, node.end.col);
        const endCol = Math.max(node.start.col, node.end.col);
        return createReferenceValue({
          sheet,
          startRow,
          startCol,
          height: (endRow - startRow) + 1,
          width: (endCol - startCol) + 1,
          values: ctx.getRangeValues(sheet, startRow, startCol, endRow, endCol),
        });
      }

      case "unaryOp": {
        const operand = evaluate(node.operand, ctx);
        if (isError(operand)) return operand;
        const num = coerceToNumeric(operand, ctx.numeric);
        if (isError(num)) return num;
        return node.op === "-" ? ctx.numeric.mul(ctx.numeric.fromNumber(-1), num) : num;
      }

      case "postfixOp": {
        const operand = evaluate(node.operand, ctx);
        if (isError(operand)) return operand;
        const num = coerceToNumeric(operand, ctx.numeric);
        if (isError(num)) return num;
        return ctx.numeric.div(num, ctx.numeric.fromNumber(100));
      }

      case "binaryOp":
        return evaluateBinaryOp(node.op, node.left, node.right, ctx);

      case "functionCall": {
        const definition = getFunctionDefinition(node.functionId);
        if (!definition) {
          return new SpreadsheetError(ErrorType.NAME, `Unknown function: ${node.sourceName}`);
        }
        return definition.impl(node.args, ctx, evaluate);
      }
    }
  } catch {
    return new SpreadsheetError(ErrorType.VALUE);
  }
}

function evaluateBinaryOp(
  op: string,
  leftNode: ASTNode,
  rightNode: ASTNode,
  ctx: EvalContext,
): FormulaResult {
  const left = evaluate(leftNode, ctx);
  if (isError(left)) return left;
  const right = evaluate(rightNode, ctx);
  if (isError(right)) return right;

  if (op === "&") {
    return coerceToText(left, ctx.numeric) + coerceToText(right, ctx.numeric);
  }

  // Comparison operators work on both strings and numbers
  if (op === ">" || op === "<" || op === ">=" || op === "<=" || op === "=" || op === "<>") {
    return compareValues(op, left, right, ctx);
  }

  // Arithmetic operators
  const l = coerceToNumeric(left, ctx.numeric);
  if (isError(l)) return l;
  const r = coerceToNumeric(right, ctx.numeric);
  if (isError(r)) return r;

  switch (op) {
    case "+": return ctx.numeric.add(l, r);
    case "-": return ctx.numeric.sub(l, r);
    case "*": return ctx.numeric.mul(l, r);
    case "/":
      if (ctx.numeric.isZero(r)) return new SpreadsheetError(ErrorType.DIV0);
      return ctx.numeric.div(l, r);
    case "^":
      return ctx.numeric.pow(l, r);
    default:
      return new SpreadsheetError(ErrorType.VALUE);
  }
}

function compareValues(
  op: string,
  left: FormulaResult,
  right: FormulaResult,
  ctx: EvalContext,
): FormulaResult {
  if (!isArrayLikeValue(left) && !isArrayLikeValue(right)) {
    return compareScalarValues(op, left, right, ctx);
  }

  if (isArrayLikeValue(left) && isArrayLikeValue(right)) {
    const leftArray = toArrayLikeResult(left);
    const rightArray = toArrayLikeResult(right);
    if (leftArray.height !== rightArray.height || leftArray.width !== rightArray.width) {
      return new SpreadsheetError(ErrorType.VALUE);
    }

    return createArrayValue({
      height: leftArray.height,
      width: leftArray.width,
      values: Array.from({ length: leftArray.height }, (_, rowIndex) => (
        Array.from({ length: leftArray.width }, (_, colIndex) => compareScalarValues(
          op,
          leftArray.values[rowIndex]?.[colIndex] ?? null,
          rightArray.values[rowIndex]?.[colIndex] ?? null,
          ctx,
        ))
      )),
    });
  }

  const arrayValue = isArrayLikeValue(left) ? left : right;
  const scalarValue = isArrayLikeValue(left) ? right : left;
  const arrayOnLeft = isArrayLikeValue(left);
  if (!isArrayLikeValue(arrayValue)) {
    return new SpreadsheetError(ErrorType.VALUE);
  }
  const liftedArray = toArrayLikeResult(arrayValue);

  return createArrayValue({
    height: liftedArray.height,
    width: liftedArray.width,
    values: Array.from({ length: liftedArray.height }, (_, rowIndex) => (
      Array.from({ length: liftedArray.width }, (_, colIndex) => {
        const arrayCell = liftedArray.values[rowIndex]?.[colIndex] ?? null;
        return compareScalarValues(
          op,
          arrayOnLeft ? arrayCell : scalarValue,
          arrayOnLeft ? scalarValue : arrayCell,
          ctx,
        );
      })
    )),
  });
}

function compareScalarValues(
  op: string,
  left: FormulaResult,
  right: FormulaResult,
  ctx: EvalContext,
): boolean {
  let l: string | number;
  let r: string | number;

  if (typeof left === "string" && typeof right === "string") {
    l = left.toLowerCase();
    r = right.toLowerCase();
  } else {
    const ln = coerceToNumeric(left, ctx.numeric);
    const rn = coerceToNumeric(right, ctx.numeric);
    if (isError(ln) || isError(rn)) {
      // Fall back to string comparison
      l = coerceToText(left, ctx.numeric);
      r = coerceToText(right, ctx.numeric);
    } else {
      l = ctx.numeric.toApproxNumber(ln);
      r = ctx.numeric.toApproxNumber(rn);
    }
  }

  switch (op) {
    case ">": return l > r;
    case "<": return l < r;
    case ">=": return l >= r;
    case "<=": return l <= r;
    case "=": return l === r;
    case "<>": return l !== r;
    default: return false;
  }
}
