import type { ASTNode } from "./ast";
import type { CellValue } from "../core/types";
import { SpreadsheetError, ErrorType, isError } from "../core/errors";
import { getFunctionDefinition } from "./functions";
import { liftBinary } from "./array-lifting";
import {
  coerceScalarToNumeric,
  coerceScalarToText,
  coerceToNumeric,
} from "./coercion";
import type { NumericBackend } from "../numeric";
import type { DateOrderPreference } from "../temporal";
import {
  createArrayValue,
  createReferenceValue,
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

      case "arrayConstant": {
        // Evaluate each element and collect into a 2-D array.
        const values: CellValue[][] = node.rows.map((row) =>
          row.map((element) => {
            const result = evaluate(element, ctx);
            // Array constants may only contain scalar values. Reject nested
            // arrays or range references (kind === "array" | "reference").
            if (
              result !== null &&
              typeof result === "object" &&
              "kind" in result &&
              ((result as { kind: unknown }).kind === "array" ||
                (result as { kind: unknown }).kind === "reference")
            ) {
              return new SpreadsheetError(ErrorType.VALUE);
            }
            return result as CellValue;
          }),
        );
        const height = values.length;
        const width = height > 0 ? values[0].length : 0;
        return createArrayValue({ height, width, values });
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

  // Comparison operators work on both strings and numbers
  if (op === ">" || op === "<" || op === ">=" || op === "<=" || op === "=" || op === "<>") {
    return compareValues(op, left, right, ctx);
  }

  if (op === "&" || op === "+" || op === "-" || op === "*" || op === "/" || op === "^") {
    return evaluateLiftedBinaryOp(op, left, right, ctx);
  }

  return new SpreadsheetError(ErrorType.VALUE);
}

function compareValues(
  op: string,
  left: FormulaResult,
  right: FormulaResult,
  ctx: EvalContext,
): FormulaResult {
  return liftBinary(
    left,
    right,
    (leftValue, rightValue) => compareScalarValues(op, leftValue, rightValue, ctx),
  );
}

function compareScalarValues(
  op: string,
  left: CellValue,
  right: CellValue,
  ctx: EvalContext,
): boolean {
  let l: string | number;
  let r: string | number;

  if (typeof left === "string" && typeof right === "string") {
    l = left.toLowerCase();
    r = right.toLowerCase();
  } else {
    const ln = coerceScalarToNumeric(left, ctx.numeric);
    const rn = coerceScalarToNumeric(right, ctx.numeric);
    if (isError(ln) || isError(rn)) {
      // Fall back to string comparison
      l = coerceScalarToText(left, ctx.numeric);
      r = coerceScalarToText(right, ctx.numeric);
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

function evaluateLiftedBinaryOp(
  op: string,
  left: FormulaResult,
  right: FormulaResult,
  ctx: EvalContext,
): FormulaResult {
  return liftBinary(
    left,
    right,
    (leftValue, rightValue) => evaluateScalarBinaryOp(op, leftValue, rightValue, ctx),
  );
}

function evaluateScalarBinaryOp(
  op: string,
  left: CellValue,
  right: CellValue,
  ctx: EvalContext,
): CellValue {
  if (op === "&") {
    return coerceScalarToText(left, ctx.numeric) + coerceScalarToText(right, ctx.numeric);
  }

  const l = coerceScalarToNumeric(left, ctx.numeric);
  if (isError(l)) return l;
  const r = coerceScalarToNumeric(right, ctx.numeric);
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
