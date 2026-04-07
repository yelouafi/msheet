import type { ASTNode } from "./ast";
import type { CellValue } from "../core/types";
import { SpreadsheetError, ErrorType, isError } from "../core/errors";
import type { EvalContext } from "./evaluator";

type FnImpl = (args: ASTNode[], ctx: EvalContext, evaluate: (node: ASTNode, ctx: EvalContext) => CellValue) => CellValue;

function collectNumbers(args: ASTNode[], ctx: EvalContext, evaluate: (node: ASTNode, ctx: EvalContext) => CellValue): number[] | SpreadsheetError {
  const numbers: number[] = [];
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
        for (const v of row) {
          if (isError(v)) return v;
          if (typeof v === "number") numbers.push(v);
          else if (typeof v === "string" && v !== "") {
            const n = Number(v);
            if (!isNaN(n)) numbers.push(n);
          }
          else if (typeof v === "boolean") numbers.push(v ? 1 : 0);
        }
      }
    } else {
      const v = evaluate(arg, ctx);
      if (isError(v)) return v;
      if (typeof v === "number") numbers.push(v);
      else if (typeof v === "boolean") numbers.push(v ? 1 : 0);
      else if (typeof v === "string" && v !== "") {
        const n = Number(v);
        if (isNaN(n)) return new SpreadsheetError(ErrorType.VALUE);
        numbers.push(n);
      }
    }
  }
  return numbers;
}

function toNumber(v: CellValue): number | SpreadsheetError {
  if (isError(v)) return v;
  if (typeof v === "number") return v;
  if (typeof v === "boolean") return v ? 1 : 0;
  if (typeof v === "string") {
    const n = Number(v);
    if (isNaN(n)) return new SpreadsheetError(ErrorType.VALUE);
    return n;
  }
  return 0;
}

const SUM: FnImpl = (args, ctx, evaluate) => {
  const nums = collectNumbers(args, ctx, evaluate);
  if (isError(nums)) return nums;
  return nums.reduce((a, b) => a + b, 0);
};

const AVG: FnImpl = (args, ctx, evaluate) => {
  const nums = collectNumbers(args, ctx, evaluate);
  if (isError(nums)) return nums;
  if (nums.length === 0) return new SpreadsheetError(ErrorType.DIV0);
  return nums.reduce((a, b) => a + b, 0) / nums.length;
};

const AVERAGE: FnImpl = AVG;

const MIN: FnImpl = (args, ctx, evaluate) => {
  const nums = collectNumbers(args, ctx, evaluate);
  if (isError(nums)) return nums;
  if (nums.length === 0) return 0;
  return Math.min(...nums);
};

const MAX: FnImpl = (args, ctx, evaluate) => {
  const nums = collectNumbers(args, ctx, evaluate);
  if (isError(nums)) return nums;
  if (nums.length === 0) return 0;
  return Math.max(...nums);
};

const COUNT: FnImpl = (args, ctx, evaluate) => {
  const nums = collectNumbers(args, ctx, evaluate);
  if (isError(nums)) return nums;
  return nums.length;
};

const IF: FnImpl = (args, ctx, evaluate) => {
  if (args.length < 2 || args.length > 3) {
    return new SpreadsheetError(ErrorType.VALUE, "IF requires 2 or 3 arguments");
  }
  const condition = evaluate(args[0], ctx);
  if (isError(condition)) return condition;
  const truthy = condition !== false && condition !== 0 && condition !== "" && condition !== null;
  if (truthy) {
    return evaluate(args[1], ctx);
  }
  return args.length === 3 ? evaluate(args[2], ctx) : false;
};

const AND: FnImpl = (args, ctx, evaluate) => {
  for (const arg of args) {
    const v = evaluate(arg, ctx);
    if (isError(v)) return v;
    if (v === false || v === 0 || v === "" || v === null) return false;
  }
  return true;
};

const OR: FnImpl = (args, ctx, evaluate) => {
  for (const arg of args) {
    const v = evaluate(arg, ctx);
    if (isError(v)) return v;
    if (v !== false && v !== 0 && v !== "" && v !== null) return true;
  }
  return false;
};

const NOT: FnImpl = (args, ctx, evaluate) => {
  if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
  const v = evaluate(args[0], ctx);
  if (isError(v)) return v;
  return v === false || v === 0 || v === "" || v === null;
};

const CONCATENATE: FnImpl = (args, ctx, evaluate) => {
  let result = "";
  for (const arg of args) {
    const v = evaluate(arg, ctx);
    if (isError(v)) return v;
    result += v === null ? "" : String(v);
  }
  return result;
};

const LEFT: FnImpl = (args, ctx, evaluate) => {
  if (args.length < 1 || args.length > 2) return new SpreadsheetError(ErrorType.VALUE);
  const text = evaluate(args[0], ctx);
  if (isError(text)) return text;
  const len = args.length === 2 ? toNumber(evaluate(args[1], ctx)) : 1;
  if (isError(len)) return len;
  return String(text ?? "").slice(0, len);
};

const RIGHT: FnImpl = (args, ctx, evaluate) => {
  if (args.length < 1 || args.length > 2) return new SpreadsheetError(ErrorType.VALUE);
  const text = evaluate(args[0], ctx);
  if (isError(text)) return text;
  const len = args.length === 2 ? toNumber(evaluate(args[1], ctx)) : 1;
  if (isError(len)) return len;
  const s = String(text ?? "");
  return s.slice(Math.max(0, s.length - len));
};

const MID: FnImpl = (args, ctx, evaluate) => {
  if (args.length !== 3) return new SpreadsheetError(ErrorType.VALUE);
  const text = evaluate(args[0], ctx);
  if (isError(text)) return text;
  const start = toNumber(evaluate(args[1], ctx));
  if (isError(start)) return start;
  const len = toNumber(evaluate(args[2], ctx));
  if (isError(len)) return len;
  return String(text ?? "").slice(start - 1, start - 1 + len);
};

const LEN: FnImpl = (args, ctx, evaluate) => {
  if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
  const v = evaluate(args[0], ctx);
  if (isError(v)) return v;
  return String(v ?? "").length;
};

const TRIM: FnImpl = (args, ctx, evaluate) => {
  if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
  const v = evaluate(args[0], ctx);
  if (isError(v)) return v;
  return String(v ?? "").trim();
};

const UPPER: FnImpl = (args, ctx, evaluate) => {
  if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
  const v = evaluate(args[0], ctx);
  if (isError(v)) return v;
  return String(v ?? "").toUpperCase();
};

const LOWER: FnImpl = (args, ctx, evaluate) => {
  if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
  const v = evaluate(args[0], ctx);
  if (isError(v)) return v;
  return String(v ?? "").toLowerCase();
};

const ABS: FnImpl = (args, ctx, evaluate) => {
  if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
  const v = toNumber(evaluate(args[0], ctx));
  if (isError(v)) return v;
  return Math.abs(v);
};

const ROUND: FnImpl = (args, ctx, evaluate) => {
  if (args.length < 1 || args.length > 2) return new SpreadsheetError(ErrorType.VALUE);
  const v = toNumber(evaluate(args[0], ctx));
  if (isError(v)) return v;
  const digits = args.length === 2 ? toNumber(evaluate(args[1], ctx)) : 0;
  if (isError(digits)) return digits;
  const factor = Math.pow(10, digits);
  return Math.round(v * factor) / factor;
};

const INT: FnImpl = (args, ctx, evaluate) => {
  if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
  const v = toNumber(evaluate(args[0], ctx));
  if (isError(v)) return v;
  return Math.floor(v);
};

const MOD: FnImpl = (args, ctx, evaluate) => {
  if (args.length !== 2) return new SpreadsheetError(ErrorType.VALUE);
  const a = toNumber(evaluate(args[0], ctx));
  if (isError(a)) return a;
  const b = toNumber(evaluate(args[1], ctx));
  if (isError(b)) return b;
  if (b === 0) return new SpreadsheetError(ErrorType.DIV0);
  return a - b * Math.floor(a / b);
};

const POWER: FnImpl = (args, ctx, evaluate) => {
  if (args.length !== 2) return new SpreadsheetError(ErrorType.VALUE);
  const base = toNumber(evaluate(args[0], ctx));
  if (isError(base)) return base;
  const exp = toNumber(evaluate(args[1], ctx));
  if (isError(exp)) return exp;
  return Math.pow(base, exp);
};

export const FUNCTIONS: Record<string, FnImpl> = {
  SUM, AVG, AVERAGE, MIN, MAX, COUNT,
  IF, AND, OR, NOT,
  CONCATENATE, LEFT, RIGHT, MID, LEN, TRIM, UPPER, LOWER,
  ABS, ROUND, INT, MOD, POWER,
};
