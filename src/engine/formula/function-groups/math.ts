import type { FormulaFunctionDefinition } from "../function-definition";
import { SpreadsheetError, ErrorType, isError } from "../../core/errors";
import { coerceToNumeric } from "../coercion";
import { getCountArg } from "./shared";

function shiftBase10(value: number, exponent: number): number {
  if (value === 0) return 0;
  const [mantissa, sourceExponent = "0"] = value.toString().split("e");
  return Number(`${mantissa}e${Number(sourceExponent) + exponent}`);
}

function normalizeNearInteger(value: number): number {
  const nearest = Math.round(value);
  return Math.abs(value - nearest) < 1e-10 ? nearest : value;
}

const RECIPROCAL_TRIG_SINGULARITY_TOLERANCE = 1e-15;

function isNearInteger(value: number): boolean {
  return Math.abs(value - Math.round(value)) < RECIPROCAL_TRIG_SINGULARITY_TOLERANCE;
}

function isNearMultipleOfPi(angle: number): boolean {
  return Number.isFinite(angle) && isNearInteger(angle / Math.PI);
}

function isNearOddHalfMultipleOfPi(angle: number): boolean {
  return Number.isFinite(angle) && isNearInteger((angle / Math.PI) - 0.5);
}

function getNumericArg(
  args: Parameters<FormulaFunctionDefinition["impl"]>[0],
  index: number,
  ctx: Parameters<FormulaFunctionDefinition["impl"]>[1],
  evaluate: Parameters<FormulaFunctionDefinition["impl"]>[2],
) {
  const value = evaluate(args[index], ctx);
  if (isError(value)) return value;
  return coerceToNumeric(value, ctx.numeric);
}

function getApproxNumberArg(
  args: Parameters<FormulaFunctionDefinition["impl"]>[0],
  index: number,
  ctx: Parameters<FormulaFunctionDefinition["impl"]>[1],
  evaluate: Parameters<FormulaFunctionDefinition["impl"]>[2],
): number | SpreadsheetError {
  const numeric = getNumericArg(args, index, ctx, evaluate);
  if (isError(numeric)) return numeric;
  return ctx.numeric.toApproxNumber(numeric);
}

function toFiniteResult(value: number, ctx: Parameters<FormulaFunctionDefinition["impl"]>[1]) {
  if (!Number.isFinite(value)) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  return ctx.numeric.fromNumber(value);
}

function roundAwayFromZero(value: number, digits: number): number {
  const shifted = normalizeNearInteger(shiftBase10(Math.abs(value), digits));
  return Math.sign(value) * shiftBase10(Math.ceil(shifted), -digits);
}

function roundTowardZero(value: number, digits: number): number {
  const shifted = normalizeNearInteger(shiftBase10(Math.abs(value), digits));
  return Math.sign(value) * shiftBase10(Math.floor(shifted), -digits);
}

function roundAwayToParity(value: number, parity: 0 | 1): number {
  let rounded = Math.ceil(normalizeNearInteger(Math.abs(value)));
  if (rounded % 2 !== parity) {
    rounded += 1;
  }
  return Math.sign(value) * rounded;
}

export const MATH_FUNCTIONS: FormulaFunctionDefinition[] = [
  {
    id: "abs",
    canonicalName: "ABS",
    category: "math",
    localizedNames: {
      en: ["ABS"],
      fr: ["ABS"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = coerceToNumeric(evaluate(args[0], ctx), ctx.numeric);
      if (isError(value)) return value;
      return ctx.numeric.abs(value);
    },
  },
  {
    id: "acos",
    canonicalName: "ACOS",
    category: "math",
    localizedNames: {
      en: ["ACOS"],
      fr: ["ACOS"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = getApproxNumberArg(args, 0, ctx, evaluate);
      if (isError(value)) return value;
      if (value < -1 || value > 1) return new SpreadsheetError(ErrorType.NUM);
      return toFiniteResult(Math.acos(value), ctx);
    },
  },
  {
    id: "acosh",
    canonicalName: "ACOSH",
    category: "math",
    localizedNames: {
      en: ["ACOSH"],
      fr: ["ACOSH"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = getApproxNumberArg(args, 0, ctx, evaluate);
      if (isError(value)) return value;
      if (value < 1) return new SpreadsheetError(ErrorType.NUM);
      return toFiniteResult(Math.acosh(value), ctx);
    },
  },
  {
    id: "acot",
    canonicalName: "ACOT",
    category: "math",
    localizedNames: {
      en: ["ACOT"],
      fr: ["ACOT"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = getApproxNumberArg(args, 0, ctx, evaluate);
      if (isError(value)) return value;
      return toFiniteResult(Math.atan2(1, value), ctx);
    },
  },
  {
    id: "acoth",
    canonicalName: "ACOTH",
    category: "math",
    localizedNames: {
      en: ["ACOTH"],
      fr: ["ACOTH"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = getApproxNumberArg(args, 0, ctx, evaluate);
      if (isError(value)) return value;
      if (Math.abs(value) <= 1) return new SpreadsheetError(ErrorType.NUM);
      return toFiniteResult(0.5 * Math.log((value + 1) / (value - 1)), ctx);
    },
  },
  {
    id: "asin",
    canonicalName: "ASIN",
    category: "math",
    localizedNames: {
      en: ["ASIN"],
      fr: ["ASIN"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = getApproxNumberArg(args, 0, ctx, evaluate);
      if (isError(value)) return value;
      if (value < -1 || value > 1) return new SpreadsheetError(ErrorType.NUM);
      return toFiniteResult(Math.asin(value), ctx);
    },
  },
  {
    id: "asinh",
    canonicalName: "ASINH",
    category: "math",
    localizedNames: {
      en: ["ASINH"],
      fr: ["ASINH"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = getApproxNumberArg(args, 0, ctx, evaluate);
      if (isError(value)) return value;
      return toFiniteResult(Math.asinh(value), ctx);
    },
  },
  {
    id: "atan",
    canonicalName: "ATAN",
    category: "math",
    localizedNames: {
      en: ["ATAN"],
      fr: ["ATAN"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = getApproxNumberArg(args, 0, ctx, evaluate);
      if (isError(value)) return value;
      return toFiniteResult(Math.atan(value), ctx);
    },
  },
  {
    id: "atan2",
    canonicalName: "ATAN2",
    category: "math",
    localizedNames: {
      en: ["ATAN2"],
      fr: ["ATAN2"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 2) return new SpreadsheetError(ErrorType.VALUE);
      const x = getApproxNumberArg(args, 0, ctx, evaluate);
      if (isError(x)) return x;
      const y = getApproxNumberArg(args, 1, ctx, evaluate);
      if (isError(y)) return y;
      if (x === 0 && y === 0) return new SpreadsheetError(ErrorType.DIV0);
      return toFiniteResult(Math.atan2(y, x), ctx);
    },
  },
  {
    id: "atanh",
    canonicalName: "ATANH",
    category: "math",
    localizedNames: {
      en: ["ATANH"],
      fr: ["ATANH"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = getApproxNumberArg(args, 0, ctx, evaluate);
      if (isError(value)) return value;
      if (value <= -1 || value >= 1) return new SpreadsheetError(ErrorType.NUM);
      return toFiniteResult(Math.atanh(value), ctx);
    },
  },
  {
    id: "degrees",
    canonicalName: "DEGREES",
    category: "math",
    localizedNames: {
      en: ["DEGREES"],
      fr: ["DEGRES"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const angle = getApproxNumberArg(args, 0, ctx, evaluate);
      if (isError(angle)) return angle;
      return toFiniteResult((angle * 180) / Math.PI, ctx);
    },
  },
  {
    id: "cos",
    canonicalName: "COS",
    category: "math",
    localizedNames: {
      en: ["COS"],
      fr: ["COS"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const angle = getApproxNumberArg(args, 0, ctx, evaluate);
      if (isError(angle)) return angle;
      return toFiniteResult(Math.cos(angle), ctx);
    },
  },
  {
    id: "cosh",
    canonicalName: "COSH",
    category: "math",
    localizedNames: {
      en: ["COSH"],
      fr: ["COSH"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = getApproxNumberArg(args, 0, ctx, evaluate);
      if (isError(value)) return value;
      return toFiniteResult(Math.cosh(value), ctx);
    },
  },
  {
    id: "cot",
    canonicalName: "COT",
    category: "math",
    localizedNames: {
      en: ["COT"],
      fr: ["COT"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const angle = getApproxNumberArg(args, 0, ctx, evaluate);
      if (isError(angle)) return angle;
      if (isNearMultipleOfPi(angle)) return new SpreadsheetError(ErrorType.DIV0);
      return toFiniteResult(Math.cos(angle) / Math.sin(angle), ctx);
    },
  },
  {
    id: "coth",
    canonicalName: "COTH",
    category: "math",
    localizedNames: {
      en: ["COTH"],
      fr: ["COTH"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = getApproxNumberArg(args, 0, ctx, evaluate);
      if (isError(value)) return value;
      if (value === 0) return new SpreadsheetError(ErrorType.DIV0);
      return toFiniteResult(1 / Math.tanh(value), ctx);
    },
  },
  {
    id: "csc",
    canonicalName: "CSC",
    category: "math",
    localizedNames: {
      en: ["CSC"],
      fr: ["CSC"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const angle = getApproxNumberArg(args, 0, ctx, evaluate);
      if (isError(angle)) return angle;
      if (isNearMultipleOfPi(angle)) return new SpreadsheetError(ErrorType.DIV0);
      return toFiniteResult(1 / Math.sin(angle), ctx);
    },
  },
  {
    id: "csch",
    canonicalName: "CSCH",
    category: "math",
    localizedNames: {
      en: ["CSCH"],
      fr: ["CSCH"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = getApproxNumberArg(args, 0, ctx, evaluate);
      if (isError(value)) return value;
      if (value === 0) return new SpreadsheetError(ErrorType.DIV0);
      return toFiniteResult(1 / Math.sinh(value), ctx);
    },
  },
  {
    id: "exp",
    canonicalName: "EXP",
    category: "math",
    localizedNames: {
      en: ["EXP"],
      fr: ["EXP"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const exponent = getApproxNumberArg(args, 0, ctx, evaluate);
      if (isError(exponent)) return exponent;
      return toFiniteResult(Math.exp(exponent), ctx);
    },
  },
  {
    id: "even",
    canonicalName: "EVEN",
    category: "math",
    localizedNames: {
      en: ["EVEN"],
      fr: ["PAIR"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = getApproxNumberArg(args, 0, ctx, evaluate);
      if (isError(value)) return value;
      return toFiniteResult(roundAwayToParity(value, 0), ctx);
    },
  },
  {
    id: "round",
    canonicalName: "ROUND",
    category: "math",
    localizedNames: {
      en: ["ROUND"],
      fr: ["ARRONDI"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length < 1 || args.length > 2) return new SpreadsheetError(ErrorType.VALUE);
      const value = coerceToNumeric(evaluate(args[0], ctx), ctx.numeric);
      if (isError(value)) return value;
      const digits = args.length === 2
        ? getCountArg(evaluate(args[1], ctx), ctx)
        : 0;
      if (isError(digits)) return digits;
      return ctx.numeric.round(value, digits);
    },
  },
  {
    id: "rounddown",
    canonicalName: "ROUNDDOWN",
    category: "math",
    localizedNames: {
      en: ["ROUNDDOWN"],
      fr: ["ARRONDI.INF"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 2) return new SpreadsheetError(ErrorType.VALUE);
      const value = getApproxNumberArg(args, 0, ctx, evaluate);
      if (isError(value)) return value;
      const digits = getCountArg(evaluate(args[1], ctx), ctx);
      if (isError(digits)) return digits;
      return toFiniteResult(roundTowardZero(value, digits), ctx);
    },
  },
  {
    id: "roundup",
    canonicalName: "ROUNDUP",
    category: "math",
    localizedNames: {
      en: ["ROUNDUP"],
      fr: ["ARRONDI.SUP"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 2) return new SpreadsheetError(ErrorType.VALUE);
      const value = getApproxNumberArg(args, 0, ctx, evaluate);
      if (isError(value)) return value;
      const digits = getCountArg(evaluate(args[1], ctx), ctx);
      if (isError(digits)) return digits;
      return toFiniteResult(roundAwayFromZero(value, digits), ctx);
    },
  },
  {
    id: "ln",
    canonicalName: "LN",
    category: "math",
    localizedNames: {
      en: ["LN"],
      fr: ["LN"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = getApproxNumberArg(args, 0, ctx, evaluate);
      if (isError(value)) return value;
      if (value <= 0) return new SpreadsheetError(ErrorType.NUM);
      return toFiniteResult(Math.log(value), ctx);
    },
  },
  {
    id: "log",
    canonicalName: "LOG",
    category: "math",
    localizedNames: {
      en: ["LOG"],
      fr: ["LOG"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length < 1 || args.length > 2) return new SpreadsheetError(ErrorType.VALUE);
      const value = getApproxNumberArg(args, 0, ctx, evaluate);
      if (isError(value)) return value;
      const base = args.length === 2
        ? getApproxNumberArg(args, 1, ctx, evaluate)
        : 10;
      if (isError(base)) return base;
      if (value <= 0 || base <= 0 || base === 1) {
        return new SpreadsheetError(ErrorType.NUM);
      }
      return toFiniteResult(Math.log(value) / Math.log(base), ctx);
    },
  },
  {
    id: "log10",
    canonicalName: "LOG10",
    category: "math",
    localizedNames: {
      en: ["LOG10"],
      fr: ["LOG10"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = getApproxNumberArg(args, 0, ctx, evaluate);
      if (isError(value)) return value;
      if (value <= 0) return new SpreadsheetError(ErrorType.NUM);
      return toFiniteResult(Math.log10(value), ctx);
    },
  },
  {
    id: "int",
    canonicalName: "INT",
    category: "math",
    localizedNames: {
      en: ["INT"],
      fr: ["ENT"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = coerceToNumeric(evaluate(args[0], ctx), ctx.numeric);
      if (isError(value)) return value;
      return ctx.numeric.floor(value);
    },
  },
  {
    id: "mod",
    canonicalName: "MOD",
    category: "math",
    localizedNames: {
      en: ["MOD"],
      fr: ["MOD"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 2) return new SpreadsheetError(ErrorType.VALUE);
      const dividend = coerceToNumeric(evaluate(args[0], ctx), ctx.numeric);
      if (isError(dividend)) return dividend;
      const divisor = coerceToNumeric(evaluate(args[1], ctx), ctx.numeric);
      if (isError(divisor)) return divisor;
      if (ctx.numeric.isZero(divisor)) return new SpreadsheetError(ErrorType.DIV0);
      return ctx.numeric.mod(dividend, divisor);
    },
  },
  {
    id: "pi",
    canonicalName: "PI",
    category: "math",
    localizedNames: {
      en: ["PI"],
      fr: ["PI"],
    },
    impl: (args, ctx) => {
      if (args.length !== 0) return new SpreadsheetError(ErrorType.VALUE);
      return ctx.numeric.fromNumber(Math.PI);
    },
  },
  {
    id: "power",
    canonicalName: "POWER",
    category: "math",
    localizedNames: {
      en: ["POWER"],
      fr: ["PUISSANCE"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 2) return new SpreadsheetError(ErrorType.VALUE);
      const base = coerceToNumeric(evaluate(args[0], ctx), ctx.numeric);
      if (isError(base)) return base;
      const exp = coerceToNumeric(evaluate(args[1], ctx), ctx.numeric);
      if (isError(exp)) return exp;
      return ctx.numeric.pow(base, exp);
    },
  },
  {
    id: "radians",
    canonicalName: "RADIANS",
    category: "math",
    localizedNames: {
      en: ["RADIANS"],
      fr: ["RADIANS"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const angle = getApproxNumberArg(args, 0, ctx, evaluate);
      if (isError(angle)) return angle;
      return toFiniteResult((angle * Math.PI) / 180, ctx);
    },
  },
  {
    id: "sec",
    canonicalName: "SEC",
    category: "math",
    localizedNames: {
      en: ["SEC"],
      fr: ["SEC"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const angle = getApproxNumberArg(args, 0, ctx, evaluate);
      if (isError(angle)) return angle;
      if (isNearOddHalfMultipleOfPi(angle)) return new SpreadsheetError(ErrorType.DIV0);
      return toFiniteResult(1 / Math.cos(angle), ctx);
    },
  },
  {
    id: "sech",
    canonicalName: "SECH",
    category: "math",
    localizedNames: {
      en: ["SECH"],
      fr: ["SECH"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = getApproxNumberArg(args, 0, ctx, evaluate);
      if (isError(value)) return value;
      return toFiniteResult(1 / Math.cosh(value), ctx);
    },
  },
  {
    id: "sin",
    canonicalName: "SIN",
    category: "math",
    localizedNames: {
      en: ["SIN"],
      fr: ["SIN"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const angle = getApproxNumberArg(args, 0, ctx, evaluate);
      if (isError(angle)) return angle;
      return toFiniteResult(Math.sin(angle), ctx);
    },
  },
  {
    id: "sinh",
    canonicalName: "SINH",
    category: "math",
    localizedNames: {
      en: ["SINH"],
      fr: ["SINH"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = getApproxNumberArg(args, 0, ctx, evaluate);
      if (isError(value)) return value;
      return toFiniteResult(Math.sinh(value), ctx);
    },
  },
  {
    id: "sign",
    canonicalName: "SIGN",
    category: "math",
    localizedNames: {
      en: ["SIGN"],
      fr: ["SIGNE"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = getNumericArg(args, 0, ctx, evaluate);
      if (isError(value)) return value;
      const comparison = ctx.numeric.compare(value, ctx.numeric.fromNumber(0));
      return ctx.numeric.fromNumber(comparison);
    },
  },
  {
    id: "sqrt",
    canonicalName: "SQRT",
    category: "math",
    localizedNames: {
      en: ["SQRT"],
      fr: ["RACINE"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = getApproxNumberArg(args, 0, ctx, evaluate);
      if (isError(value)) return value;
      if (value < 0) return new SpreadsheetError(ErrorType.NUM);
      return toFiniteResult(Math.sqrt(value), ctx);
    },
  },
  {
    id: "sqrtpi",
    canonicalName: "SQRTPI",
    category: "math",
    localizedNames: {
      en: ["SQRTPI"],
      fr: ["SQRTPI"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = getApproxNumberArg(args, 0, ctx, evaluate);
      if (isError(value)) return value;
      if (value < 0) return new SpreadsheetError(ErrorType.NUM);
      return toFiniteResult(Math.sqrt(value * Math.PI), ctx);
    },
  },
  {
    id: "tan",
    canonicalName: "TAN",
    category: "math",
    localizedNames: {
      en: ["TAN"],
      fr: ["TAN"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const angle = getApproxNumberArg(args, 0, ctx, evaluate);
      if (isError(angle)) return angle;
      return toFiniteResult(Math.tan(angle), ctx);
    },
  },
  {
    id: "tanh",
    canonicalName: "TANH",
    category: "math",
    localizedNames: {
      en: ["TANH"],
      fr: ["TANH"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = getApproxNumberArg(args, 0, ctx, evaluate);
      if (isError(value)) return value;
      return toFiniteResult(Math.tanh(value), ctx);
    },
  },
  {
    id: "trunc",
    canonicalName: "TRUNC",
    category: "math",
    localizedNames: {
      en: ["TRUNC"],
      fr: ["TRONQUE"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length < 1 || args.length > 2) return new SpreadsheetError(ErrorType.VALUE);
      const value = getApproxNumberArg(args, 0, ctx, evaluate);
      if (isError(value)) return value;
      const digits = args.length === 2
        ? getCountArg(evaluate(args[1], ctx), ctx)
        : 0;
      if (isError(digits)) return digits;
      return toFiniteResult(roundTowardZero(value, digits), ctx);
    },
  },
  {
    id: "quotient",
    canonicalName: "QUOTIENT",
    category: "math",
    localizedNames: {
      en: ["QUOTIENT"],
      fr: ["QUOTIENT"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 2) return new SpreadsheetError(ErrorType.VALUE);
      const numerator = getApproxNumberArg(args, 0, ctx, evaluate);
      if (isError(numerator)) return numerator;
      const denominator = getApproxNumberArg(args, 1, ctx, evaluate);
      if (isError(denominator)) return denominator;
      if (denominator === 0) return new SpreadsheetError(ErrorType.DIV0);
      return toFiniteResult(Math.trunc(normalizeNearInteger(numerator / denominator)), ctx);
    },
  },
  {
    id: "odd",
    canonicalName: "ODD",
    category: "math",
    localizedNames: {
      en: ["ODD"],
      fr: ["IMPAIR"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = getApproxNumberArg(args, 0, ctx, evaluate);
      if (isError(value)) return value;
      return toFiniteResult(roundAwayToParity(value, 1), ctx);
    },
  },
];
