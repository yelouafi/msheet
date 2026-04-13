import type { ASTNode } from "./ast";
import type { CellValue } from "../core/types";
import { SpreadsheetError, ErrorType, isError } from "../core/errors";
import type { EvalContext } from "./evaluator";
import {
  coerceToNumeric,
  coerceToText,
  isTruthyValue,
} from "./coercion";
import type { NumericValue } from "../numeric";

type FnImpl = (
  args: ASTNode[],
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => CellValue,
) => CellValue;

function collectNumbers(
  args: ASTNode[],
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => CellValue,
): NumericValue[] | SpreadsheetError {
  const numbers: NumericValue[] = [];
  for (const arg of args) {
    if (arg.type === "range") {
      const values = ctx.getRangeValues(
        arg.start.sheet ?? ctx.currentSheet,
        Math.min(arg.start.row, arg.end.row),
        Math.min(arg.start.col, arg.end.col),
        Math.max(arg.start.row, arg.end.row),
        Math.max(arg.start.col, arg.end.col),
      );
      for (const row of values) {
        for (const value of row) {
          if (isError(value)) return value;
          if (value === null || value === "") continue;
          const numeric = coerceToNumeric(value, ctx.numeric);
          if (isError(numeric)) {
            if (typeof value === "string") continue;
            return numeric;
          }
          numbers.push(numeric);
        }
      }
      continue;
    }

    const value = evaluate(arg, ctx);
    if (isError(value)) return value;
    if (value === null || value === "") continue;
    const numeric = coerceToNumeric(value, ctx.numeric);
    if (isError(numeric)) return numeric;
    numbers.push(numeric);
  }
  return numbers;
}

function sumNumbers(numbers: NumericValue[], ctx: EvalContext): NumericValue {
  let total = ctx.numeric.fromNumber(0);
  for (const value of numbers) {
    total = ctx.numeric.add(total, value);
  }
  return total;
}

function getCountArg(
  value: CellValue,
  ctx: EvalContext,
): number | SpreadsheetError {
  const numeric = coerceToNumeric(value, ctx.numeric);
  if (isError(numeric)) return numeric;
  return Math.trunc(ctx.numeric.toApproxNumber(numeric));
}

const SUM: FnImpl = (args, ctx, evaluate) => {
  const nums = collectNumbers(args, ctx, evaluate);
  if (isError(nums)) return nums;
  return sumNumbers(nums, ctx);
};

const AVG: FnImpl = (args, ctx, evaluate) => {
  const nums = collectNumbers(args, ctx, evaluate);
  if (isError(nums)) return nums;
  if (nums.length === 0) return new SpreadsheetError(ErrorType.DIV0);
  return ctx.numeric.div(
    sumNumbers(nums, ctx),
    ctx.numeric.fromNumber(nums.length),
  );
};

const AVERAGE: FnImpl = AVG;

const MIN: FnImpl = (args, ctx, evaluate) => {
  const nums = collectNumbers(args, ctx, evaluate);
  if (isError(nums)) return nums;
  if (nums.length === 0) return ctx.numeric.fromNumber(0);
  return nums.reduce((smallest, current) =>
    ctx.numeric.compare(current, smallest) < 0 ? current : smallest,
  );
};

const MAX: FnImpl = (args, ctx, evaluate) => {
  const nums = collectNumbers(args, ctx, evaluate);
  if (isError(nums)) return nums;
  if (nums.length === 0) return ctx.numeric.fromNumber(0);
  return nums.reduce((largest, current) =>
    ctx.numeric.compare(current, largest) > 0 ? current : largest,
  );
};

const COUNT: FnImpl = (args, ctx, evaluate) => {
  const nums = collectNumbers(args, ctx, evaluate);
  if (isError(nums)) return nums;
  return ctx.numeric.fromNumber(nums.length);
};

const IF: FnImpl = (args, ctx, evaluate) => {
  if (args.length < 2 || args.length > 3) {
    return new SpreadsheetError(ErrorType.VALUE, "IF requires 2 or 3 arguments");
  }
  const condition = evaluate(args[0], ctx);
  if (isError(condition)) return condition;
  if (isTruthyValue(condition, ctx.numeric)) {
    return evaluate(args[1], ctx);
  }
  return args.length === 3 ? evaluate(args[2], ctx) : false;
};

const AND: FnImpl = (args, ctx, evaluate) => {
  for (const arg of args) {
    const value = evaluate(arg, ctx);
    if (isError(value)) return value;
    if (!isTruthyValue(value, ctx.numeric)) return false;
  }
  return true;
};

const OR: FnImpl = (args, ctx, evaluate) => {
  for (const arg of args) {
    const value = evaluate(arg, ctx);
    if (isError(value)) return value;
    if (isTruthyValue(value, ctx.numeric)) return true;
  }
  return false;
};

const NOT: FnImpl = (args, ctx, evaluate) => {
  if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
  const value = evaluate(args[0], ctx);
  if (isError(value)) return value;
  return !isTruthyValue(value, ctx.numeric);
};

const CONCATENATE: FnImpl = (args, ctx, evaluate) => {
  let result = "";
  for (const arg of args) {
    const value = evaluate(arg, ctx);
    if (isError(value)) return value;
    result += coerceToText(value, ctx.numeric);
  }
  return result;
};

const LEFT: FnImpl = (args, ctx, evaluate) => {
  if (args.length < 1 || args.length > 2) return new SpreadsheetError(ErrorType.VALUE);
  const text = evaluate(args[0], ctx);
  if (isError(text)) return text;
  const len = args.length === 2
    ? getCountArg(evaluate(args[1], ctx), ctx)
    : 1;
  if (isError(len)) return len;
  return coerceToText(text, ctx.numeric).slice(0, len);
};

const RIGHT: FnImpl = (args, ctx, evaluate) => {
  if (args.length < 1 || args.length > 2) return new SpreadsheetError(ErrorType.VALUE);
  const text = evaluate(args[0], ctx);
  if (isError(text)) return text;
  const len = args.length === 2
    ? getCountArg(evaluate(args[1], ctx), ctx)
    : 1;
  if (isError(len)) return len;
  const stringValue = coerceToText(text, ctx.numeric);
  return stringValue.slice(Math.max(0, stringValue.length - len));
};

const MID: FnImpl = (args, ctx, evaluate) => {
  if (args.length !== 3) return new SpreadsheetError(ErrorType.VALUE);
  const text = evaluate(args[0], ctx);
  if (isError(text)) return text;
  const start = getCountArg(evaluate(args[1], ctx), ctx);
  if (isError(start)) return start;
  const len = getCountArg(evaluate(args[2], ctx), ctx);
  if (isError(len)) return len;
  return coerceToText(text, ctx.numeric).slice(start - 1, start - 1 + len);
};

const LEN: FnImpl = (args, ctx, evaluate) => {
  if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
  const value = evaluate(args[0], ctx);
  if (isError(value)) return value;
  return ctx.numeric.fromNumber(coerceToText(value, ctx.numeric).length);
};

const TRIM: FnImpl = (args, ctx, evaluate) => {
  if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
  const value = evaluate(args[0], ctx);
  if (isError(value)) return value;
  return coerceToText(value, ctx.numeric).trim();
};

const UPPER: FnImpl = (args, ctx, evaluate) => {
  if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
  const value = evaluate(args[0], ctx);
  if (isError(value)) return value;
  return coerceToText(value, ctx.numeric).toUpperCase();
};

const LOWER: FnImpl = (args, ctx, evaluate) => {
  if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
  const value = evaluate(args[0], ctx);
  if (isError(value)) return value;
  return coerceToText(value, ctx.numeric).toLowerCase();
};

const ABS: FnImpl = (args, ctx, evaluate) => {
  if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
  const value = coerceToNumeric(evaluate(args[0], ctx), ctx.numeric);
  if (isError(value)) return value;
  return ctx.numeric.abs(value);
};

const ROUND: FnImpl = (args, ctx, evaluate) => {
  if (args.length < 1 || args.length > 2) return new SpreadsheetError(ErrorType.VALUE);
  const value = coerceToNumeric(evaluate(args[0], ctx), ctx.numeric);
  if (isError(value)) return value;
  const digits = args.length === 2
    ? getCountArg(evaluate(args[1], ctx), ctx)
    : 0;
  if (isError(digits)) return digits;
  return ctx.numeric.round(value, digits);
};

const INT: FnImpl = (args, ctx, evaluate) => {
  if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
  const value = coerceToNumeric(evaluate(args[0], ctx), ctx.numeric);
  if (isError(value)) return value;
  return ctx.numeric.floor(value);
};

const MOD: FnImpl = (args, ctx, evaluate) => {
  if (args.length !== 2) return new SpreadsheetError(ErrorType.VALUE);
  const dividend = coerceToNumeric(evaluate(args[0], ctx), ctx.numeric);
  if (isError(dividend)) return dividend;
  const divisor = coerceToNumeric(evaluate(args[1], ctx), ctx.numeric);
  if (isError(divisor)) return divisor;
  if (ctx.numeric.isZero(divisor)) return new SpreadsheetError(ErrorType.DIV0);
  return ctx.numeric.mod(dividend, divisor);
};

const POWER: FnImpl = (args, ctx, evaluate) => {
  if (args.length !== 2) return new SpreadsheetError(ErrorType.VALUE);
  const base = coerceToNumeric(evaluate(args[0], ctx), ctx.numeric);
  if (isError(base)) return base;
  const exp = coerceToNumeric(evaluate(args[1], ctx), ctx.numeric);
  if (isError(exp)) return exp;
  return ctx.numeric.pow(base, exp);
};

export const FUNCTIONS: Record<string, FnImpl> = {
  SUM, AVG, AVERAGE, MIN, MAX, COUNT,
  IF, AND, OR, NOT,
  CONCATENATE, LEFT, RIGHT, MID, LEN, TRIM, UPPER, LOWER,
  ABS, ROUND, INT, MOD, POWER,
};
