import type { ASTNode } from "@msheet/formula/ast";
import type { CellRef } from "@msheet/core/types";
import type { CellValue } from "@msheet/core/types";
import { SpreadsheetError, ErrorType, isError } from "@msheet/core/errors";
import type { EvalContext } from "@msheet/formula/eval-context";
import { getFunctionDefinition } from "@msheet/formula-language";
import { executeFormulaFunction } from "@msheet/formula/function-runner";
import { liftBinary } from "@msheet/formula/array-lifting";
import { extractLambdaDefinition, invokeLambda } from "@msheet/formula/lambda";
import {
  coerceScalarToNumeric,
  coerceScalarToText,
  coerceToNumeric,
} from "@msheet/formula/coercion";
import {
  createArrayValue,
  createReferenceValue,
  isArrayLikeValue,
  isReferenceValue,
  type FormulaResult,
} from "@msheet/formula/reference-value";
export type { EvalContext } from "@msheet/formula/eval-context";

function createReferenceFromCellRef(
  ref: CellRef,
  ctx: EvalContext,
) {
  const sheet = ref.sheet ?? ctx.currentSheet;
  return createReferenceValue({
    sheet,
    startRow: ref.row,
    startCol: ref.col,
    height: 1,
    width: 1,
    values: ctx.getRangeValues(sheet, ref.row, ref.col, ref.row, ref.col),
  });
}

function resolveReferenceEndpoint(
  node: ASTNode,
  ctx: EvalContext,
): ReturnType<typeof createReferenceValue> | SpreadsheetError {
  if (node.type === "cellRef") {
    return createReferenceFromCellRef(node.ref, ctx);
  }

  if (node.type === "range") {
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

  if (node.type === "structuredReference") {
    const resolved = ctx.resolveStructuredReference?.(node);
    return isReferenceValue(resolved) ? resolved : new SpreadsheetError(ErrorType.VALUE);
  }

  const value = evaluate(node, ctx);
  return isReferenceValue(value)
    ? value
    : new SpreadsheetError(ErrorType.VALUE);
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
      {
        const normalized = node.name.trim().toUpperCase();
        return (node.qualifier ? undefined : ctx.names?.[normalized])
          ?? ctx.resolveDefinedName?.(normalized, node.qualifier)
          ?? new SpreadsheetError(ErrorType.NAME, `Unknown name: ${node.name}`);
      }

      case "structuredReference":
        return ctx.resolveStructuredReference?.(node)
          ?? new SpreadsheetError(ErrorType.REF);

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

      case "referenceRange": {
        const start = createReferenceFromCellRef(node.start, ctx);
        const end = resolveReferenceEndpoint(node.end, ctx);
        if (isError(end)) return end;
        if (start.sheet !== end.sheet) return new SpreadsheetError(ErrorType.VALUE);

        const endRow = end.startRow + end.height - 1;
        const endCol = end.startCol + end.width - 1;
        const startRow = Math.min(start.startRow, endRow);
        const lastRow = Math.max(start.startRow, endRow);
        const startCol = Math.min(start.startCol, endCol);
        const lastCol = Math.max(start.startCol, endCol);
        return createReferenceValue({
          sheet: start.sheet,
          startRow,
          startCol,
          height: (lastRow - startRow) + 1,
          width: (lastCol - startCol) + 1,
          values: ctx.getRangeValues(start.sheet, startRow, startCol, lastRow, lastCol),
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
        const definition = getFunctionDefinition(node.functionId, {
          functionRegistry: ctx.functionRegistry,
        });
        if (!definition) {
          return new SpreadsheetError(ErrorType.NAME, `Unknown function: ${node.sourceName}`);
        }
        return executeFormulaFunction(definition, node.args, ctx, evaluate);
      }

      case "call": {
        const resolved = node.callee.type === "name"
          ? ctx.resolveDefinedNameExpression?.(node.callee.name, node.callee.qualifier)
          : undefined;
        if (node.callee.type === "name" && !resolved) {
          return new SpreadsheetError(ErrorType.NAME, `Unknown function: ${node.callee.name}`);
        }
        const lambda = extractLambdaDefinition(resolved?.node ?? node.callee);
        if (lambda === null) return new SpreadsheetError(ErrorType.VALUE);
        if (isError(lambda)) return lambda;

        const args: FormulaResult[] = [];
        for (const arg of node.args) {
          const value = evaluate(arg, ctx);
          if (isError(value)) return value;
          args.push(value);
        }
        const invocationContext = resolved ? Object.create(ctx) as EvalContext : ctx;
        if (resolved?.currentSheet) invocationContext.currentSheet = resolved.currentSheet;
        if (resolved?.currentCell) invocationContext.currentCell = resolved.currentCell;
        return invokeLambda(lambda, args, invocationContext, evaluate);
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

      case "union": {
        const values: CellValue[][] = [];
        for (const area of node.areas) {
          const result = evaluate(area, ctx);
          if (isError(result)) return result;
          if (isArrayLikeValue(result)) {
            for (const row of result.values) {
              for (const value of row) values.push([value]);
            }
          } else {
            values.push([result]);
          }
        }
        return createArrayValue({ height: values.length, width: 1, values });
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
