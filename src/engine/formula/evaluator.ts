import type { ASTNode } from "./ast";
import type { CellValue } from "../core/types";
import { SpreadsheetError, ErrorType, isError } from "../core/errors";
import { FUNCTIONS } from "./functions";

export interface EvalContext {
  getCellValue(sheet: string, row: number, col: number): CellValue;
  getRangeValues(sheet: string, startRow: number, startCol: number, endRow: number, endCol: number): CellValue[][];
  currentSheet: string;
}

function toNumber(v: CellValue): number | SpreadsheetError {
  if (isError(v)) return v;
  if (typeof v === "number") return v;
  if (typeof v === "boolean") return v ? 1 : 0;
  if (typeof v === "string") {
    if (v === "") return 0;
    const n = Number(v);
    if (isNaN(n)) return new SpreadsheetError(ErrorType.VALUE);
    return n;
  }
  return 0;
}

export function evaluate(node: ASTNode, ctx: EvalContext): CellValue {
  switch (node.type) {
    case "number":
      return node.value;

    case "string":
      return node.value;

    case "boolean":
      return node.value;

    case "error":
      return new SpreadsheetError(node.errorType);

    case "cellRef": {
      const sheet = node.ref.sheet ?? ctx.currentSheet;
      return ctx.getCellValue(sheet, node.ref.row, node.ref.col);
    }

    case "range":
      return new SpreadsheetError(ErrorType.VALUE, "Range used outside of function");

    case "unaryOp": {
      const operand = evaluate(node.operand, ctx);
      if (isError(operand)) return operand;
      const num = toNumber(operand);
      if (isError(num)) return num;
      return node.op === "-" ? -num : num;
    }

    case "binaryOp":
      return evaluateBinaryOp(node.op, node.left, node.right, ctx);

    case "functionCall": {
      const fn = FUNCTIONS[node.name];
      if (!fn) return new SpreadsheetError(ErrorType.NAME, `Unknown function: ${node.name}`);
      return fn(node.args, ctx, evaluate);
    }
  }
}

function evaluateBinaryOp(
  op: string,
  leftNode: ASTNode,
  rightNode: ASTNode,
  ctx: EvalContext,
): CellValue {
  const left = evaluate(leftNode, ctx);
  if (isError(left)) return left;
  const right = evaluate(rightNode, ctx);
  if (isError(right)) return right;

  if (op === "&") {
    return String(left ?? "") + String(right ?? "");
  }

  // Comparison operators work on both strings and numbers
  if (op === ">" || op === "<" || op === ">=" || op === "<=" || op === "=" || op === "<>") {
    return compareValues(op, left, right);
  }

  // Arithmetic operators
  const l = toNumber(left);
  if (isError(l)) return l;
  const r = toNumber(right);
  if (isError(r)) return r;

  switch (op) {
    case "+": return l + r;
    case "-": return l - r;
    case "*": return l * r;
    case "/":
      if (r === 0) return new SpreadsheetError(ErrorType.DIV0);
      return l / r;
    default:
      return new SpreadsheetError(ErrorType.VALUE);
  }
}

function compareValues(op: string, left: CellValue, right: CellValue): boolean {
  let l: string | number;
  let r: string | number;

  if (typeof left === "string" && typeof right === "string") {
    l = left.toLowerCase();
    r = right.toLowerCase();
  } else {
    const ln = toNumber(left);
    const rn = toNumber(right);
    if (isError(ln) || isError(rn)) {
      // Fall back to string comparison
      l = String(left ?? "");
      r = String(right ?? "");
    } else {
      l = ln;
      r = rn;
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
