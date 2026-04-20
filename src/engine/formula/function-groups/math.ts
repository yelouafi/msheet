import type { CellValue } from "../../core/types";
import type { FormulaFunctionDefinition } from "../function-definition";
import { SpreadsheetError, ErrorType, isError } from "../../core/errors";
import { liftBinary, liftTernary, liftUnary } from "../array-lifting";
import { coerceScalarToNumeric, coerceToNumeric } from "../coercion";
import { isNumericValue, type NumericValue } from "../../numeric";
import { collectNumbers } from "./shared";
import { isArrayLikeValue, type FormulaResult } from "../reference-value";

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
// Excel documents that COT, CSC, and SEC require |number| < 2^27.
const RECIPROCAL_TRIG_MAX_ABS = Math.pow(2, 27);
const MAX_RANDOM_INTEGER = Number.MAX_SAFE_INTEGER;
type MathEvalContext = Parameters<FormulaFunctionDefinition["impl"]>[1];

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

function getScalarNumericArg(
  value: CellValue,
  ctx: MathEvalContext,
): NumericValue | SpreadsheetError {
  const numeric = coerceScalarToNumeric(value, ctx.numeric);
  if (isError(numeric)) return numeric;
  return numeric;
}

function getScalarApproxNumberArg(
  value: CellValue,
  ctx: MathEvalContext,
): number | SpreadsheetError {
  const numeric = getScalarNumericArg(value, ctx);
  if (isError(numeric)) return numeric;
  return ctx.numeric.toApproxNumber(numeric);
}

function getScalarCountArg(
  value: CellValue,
  ctx: MathEvalContext,
): number | SpreadsheetError {
  const numeric = getScalarNumericArg(value, ctx);
  if (isError(numeric)) return numeric;
  return Math.trunc(ctx.numeric.toApproxNumber(numeric));
}

function getScalarTruncatedArg(
  value: CellValue,
  ctx: MathEvalContext,
): number | SpreadsheetError {
  const approxValue = getScalarApproxNumberArg(value, ctx);
  if (isError(approxValue)) return approxValue;
  return Math.trunc(approxValue);
}

function getScalarNonNegativeTruncatedArg(
  value: CellValue,
  ctx: MathEvalContext,
): number | SpreadsheetError {
  const approxValue = getScalarApproxNumberArg(value, ctx);
  if (isError(approxValue)) return approxValue;
  if (approxValue < 0) return new SpreadsheetError(ErrorType.NUM);
  return Math.trunc(approxValue);
}

function liftUnaryNumeric(
  value: FormulaResult,
  ctx: MathEvalContext,
  mapNumeric: (value: NumericValue) => CellValue,
): FormulaResult {
  return liftUnary(value, (cell) => {
    const numeric = getScalarNumericArg(cell, ctx);
    if (isError(numeric)) return numeric;
    return mapNumeric(numeric);
  });
}

function liftUnaryApproxNumber(
  value: FormulaResult,
  ctx: MathEvalContext,
  mapApproxValue: (value: number) => CellValue,
): FormulaResult {
  return liftUnary(value, (cell) => {
    const approxValue = getScalarApproxNumberArg(cell, ctx);
    if (isError(approxValue)) return approxValue;
    return mapApproxValue(approxValue);
  });
}

function liftBinaryNumeric(
  left: FormulaResult,
  right: FormulaResult,
  ctx: MathEvalContext,
  mapCell: (left: NumericValue, right: NumericValue) => CellValue,
): FormulaResult {
  return liftBinary(left, right, (leftCell, rightCell) => {
    const leftNumeric = getScalarNumericArg(leftCell, ctx);
    if (isError(leftNumeric)) return leftNumeric;
    const rightNumeric = getScalarNumericArg(rightCell, ctx);
    if (isError(rightNumeric)) return rightNumeric;
    return mapCell(leftNumeric, rightNumeric);
  });
}

function liftBinaryApproxNumbers(
  left: FormulaResult,
  right: FormulaResult,
  ctx: MathEvalContext,
  mapCell: (left: number, right: number) => CellValue,
): FormulaResult {
  return liftBinary(left, right, (leftCell, rightCell) => {
    const leftApproxValue = getScalarApproxNumberArg(leftCell, ctx);
    if (isError(leftApproxValue)) return leftApproxValue;
    const rightApproxValue = getScalarApproxNumberArg(rightCell, ctx);
    if (isError(rightApproxValue)) return rightApproxValue;
    return mapCell(leftApproxValue, rightApproxValue);
  });
}

function liftTernaryApproxNumbers(
  first: FormulaResult,
  second: FormulaResult,
  third: FormulaResult,
  ctx: MathEvalContext,
  mapCell: (first: number, second: number, third: number) => CellValue,
): FormulaResult {
  return liftTernary(first, second, third, (firstCell, secondCell, thirdCell) => {
    const firstApproxValue = getScalarApproxNumberArg(firstCell, ctx);
    if (isError(firstApproxValue)) return firstApproxValue;
    const secondApproxValue = getScalarApproxNumberArg(secondCell, ctx);
    if (isError(secondApproxValue)) return secondApproxValue;
    const thirdApproxValue = getScalarApproxNumberArg(thirdCell, ctx);
    if (isError(thirdApproxValue)) return thirdApproxValue;
    return mapCell(firstApproxValue, secondApproxValue, thirdApproxValue);
  });
}

function liftBinaryNumericAndDigits(
  value: FormulaResult,
  digits: FormulaResult,
  ctx: MathEvalContext,
  mapCell: (value: NumericValue, digits: number) => CellValue,
): FormulaResult {
  return liftBinary(value, digits, (valueCell, digitsCell) => {
    const numeric = getScalarNumericArg(valueCell, ctx);
    if (isError(numeric)) return numeric;
    const digitCount = getScalarCountArg(digitsCell, ctx);
    if (isError(digitCount)) return digitCount;
    return mapCell(numeric, digitCount);
  });
}

function liftBinaryApproxNumberAndDigits(
  value: FormulaResult,
  digits: FormulaResult,
  ctx: MathEvalContext,
  mapCell: (value: number, digits: number) => CellValue,
): FormulaResult {
  return liftBinary(value, digits, (valueCell, digitsCell) => {
    const approxValue = getScalarApproxNumberArg(valueCell, ctx);
    if (isError(approxValue)) return approxValue;
    const digitCount = getScalarCountArg(digitsCell, ctx);
    if (isError(digitCount)) return digitCount;
    return mapCell(approxValue, digitCount);
  });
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
  // For zero, treat it as positive (round away from zero toward +parity).
  const sign = value === 0 ? 1 : Math.sign(value);
  let rounded = Math.ceil(normalizeNearInteger(Math.abs(value)));
  if (rounded % 2 !== parity) {
    rounded += 1;
  }
  return sign * rounded;
}

const SCALAR_ROUNDING_TOLERANCE = 1e-12;

function isZeroish(value: number): boolean {
  return Math.abs(value) < SCALAR_ROUNDING_TOLERANCE;
}

function roundToMultiple(
  value: number,
  significance: number,
  rounder: (value: number) => number,
): number {
  const quotient = normalizeNearInteger(value / significance);
  return normalizeNearInteger(rounder(quotient) * significance);
}

function hasLegacyCeilingMixedSignError(value: number, significance: number): boolean {
  if (value > 0 && significance < 0) return true;
  if (!(value < 0 && significance > 0)) return false;

  // The current audit contract mixes modern worksheet examples such as
  // CEILING(-2.5, 2) -> -2 with the legacy compatibility rule that some
  // mixed-sign integer cases still surface #NUM!.
  if (!isNearInteger(value) || !isNearInteger(significance)) return false;
  return !isNearInteger(value / significance);
}

function preciseCeiling(value: number, significance: number): number {
  const absSignificance = Math.abs(significance);
  if (isZeroish(value) || isZeroish(absSignificance)) return 0;
  return roundToMultiple(value, absSignificance, Math.ceil);
}

function preciseFloor(value: number, significance: number): number {
  const absSignificance = Math.abs(significance);
  if (isZeroish(value) || isZeroish(absSignificance)) return 0;
  return roundToMultiple(value, absSignificance, Math.floor);
}

function ceilingMath(value: number, significance: number, mode: number): number {
  const absSignificance = Math.abs(significance);
  if (isZeroish(value) || isZeroish(absSignificance)) return 0;
  if (value >= 0 || isZeroish(mode)) {
    return roundToMultiple(value, absSignificance, Math.ceil);
  }
  return roundToMultiple(value, absSignificance, Math.floor);
}

function floorMath(value: number, significance: number, mode: number): number {
  const absSignificance = Math.abs(significance);
  if (isZeroish(value) || isZeroish(absSignificance)) return 0;
  if (value >= 0 || !isZeroish(mode)) {
    return roundToMultiple(value, absSignificance, value >= 0 ? Math.floor : Math.ceil);
  }
  return roundToMultiple(value, absSignificance, Math.floor);
}

function factorial(value: number): number {
  let result = 1;
  for (let current = 2; current <= value; current += 1) {
    result *= current;
    if (!Number.isFinite(result)) return Number.POSITIVE_INFINITY;
  }
  return result;
}

function doubleFactorial(value: number): number {
  let result = 1;
  for (let current = value; current > 1; current -= 2) {
    result *= current;
    if (!Number.isFinite(result)) return Number.POSITIVE_INFINITY;
  }
  return result;
}

function combinations(number: number, chosen: number): number {
  const width = Math.min(chosen, number - chosen);
  let result = 1;
  for (let index = 1; index <= width; index += 1) {
    result = (result * (number - width + index)) / index;
    if (!Number.isFinite(result)) return Number.POSITIVE_INFINITY;
  }
  return normalizeNearInteger(result);
}

function permutations(number: number, chosen: number): number {
  let result = 1;
  for (let index = 0; index < chosen; index += 1) {
    result *= number - index;
    if (!Number.isFinite(result)) return Number.POSITIVE_INFINITY;
  }
  return normalizeNearInteger(result);
}

function roundHalfAwayFromZero(value: number): number {
  const magnitude = Math.abs(normalizeNearInteger(value));
  return Math.sign(value) * Math.floor(magnitude + 0.5);
}

function collectIntegerArgs(
  args: Parameters<FormulaFunctionDefinition["impl"]>[0],
  ctx: Parameters<FormulaFunctionDefinition["impl"]>[1],
  evaluate: Parameters<FormulaFunctionDefinition["impl"]>[2],
): number[] | SpreadsheetError {
  const values = collectNumbers(args, ctx, evaluate);
  if (isError(values)) return values;
  const integers: number[] = [];
  for (const value of values) {
    const integer = Math.trunc(ctx.numeric.toApproxNumber(value));
    if (!Number.isFinite(integer) || Math.abs(integer) > Number.MAX_SAFE_INTEGER) {
      return new SpreadsheetError(ErrorType.NUM);
    }
    integers.push(integer);
  }
  return integers;
}

function greatestCommonDivisor(left: number, right: number): number {
  let a = Math.abs(left);
  let b = Math.abs(right);
  while (b !== 0) {
    const remainder = a % b;
    a = b;
    b = remainder;
  }
  return a;
}

function leastCommonMultiple(left: number, right: number): number {
  if (left === 0 || right === 0) return 0;
  return normalizeNearInteger(Math.abs((left / greatestCommonDivisor(left, right)) * right));
}

function multinomial(values: number[]): number {
  let total = 0;
  let result = 1;
  for (const value of values) {
    result *= combinations(total + value, value);
    if (!Number.isFinite(result)) return Number.POSITIVE_INFINITY;
    total += value;
  }
  return normalizeNearInteger(result);
}

function collectSeriesCoefficients(
  arg: Parameters<FormulaFunctionDefinition["impl"]>[0][number],
  ctx: Parameters<FormulaFunctionDefinition["impl"]>[1],
  evaluate: Parameters<FormulaFunctionDefinition["impl"]>[2],
): number[] | SpreadsheetError {
  if (arg.type !== "range") {
    const value = coerceToNumeric(evaluate(arg, ctx), ctx.numeric);
    if (isError(value)) return value;
    return [ctx.numeric.toApproxNumber(value)];
  }

  const values = ctx.getRangeValues(
    arg.start.sheet ?? ctx.currentSheet,
    Math.min(arg.start.row, arg.end.row),
    Math.min(arg.start.col, arg.end.col),
    Math.max(arg.start.row, arg.end.row),
    Math.max(arg.start.col, arg.end.col),
  );
  const coefficients: number[] = [];
  for (const row of values) {
    for (const value of row) {
      if (isError(value)) return value;
      const numeric = coerceScalarToNumeric(value, ctx.numeric);
      if (isError(numeric)) return numeric;
      coefficients.push(ctx.numeric.toApproxNumber(numeric));
    }
  }
  return coefficients;
}

function sumSquaresFromArgs(
  args: Parameters<FormulaFunctionDefinition["impl"]>[0],
  ctx: Parameters<FormulaFunctionDefinition["impl"]>[1],
  evaluate: Parameters<FormulaFunctionDefinition["impl"]>[2],
): number | SpreadsheetError {
  let total = 0;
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
          if (typeof value === "number") {
            total += value * value;
            continue;
          }
          if (isNumericValue(value)) {
            const numeric = ctx.numeric.toApproxNumber(value);
            total += numeric * numeric;
          }
        }
      }
      continue;
    }

    const evaluated = evaluate(arg, ctx);
    if (isError(evaluated)) return evaluated;
    if (isArrayLikeValue(evaluated)) {
      for (const row of evaluated.values) {
        for (const value of row) {
          if (typeof value === "number") {
            total += value * value;
            continue;
          }
          if (isNumericValue(value)) {
            const numeric = ctx.numeric.toApproxNumber(value);
            total += numeric * numeric;
          }
        }
      }
      continue;
    }

    const value = coerceToNumeric(evaluated, ctx.numeric);
    if (isError(value)) return value;
    const numeric = ctx.numeric.toApproxNumber(value);
    total += numeric * numeric;
  }
  return total;
}

// ── Bitwise helper constants and functions ────────────────────────────────────
const BITWISE_MAX = 281474976710655; // 2^48 - 1

function validateBitwiseOperand(value: number): SpreadsheetError | number {
  // Must be a non-negative integer in [0, 2^48-1]
  if (value < 0) return new SpreadsheetError(ErrorType.NUM);
  if (Math.trunc(value) !== value) return new SpreadsheetError(ErrorType.NUM);
  if (value > BITWISE_MAX) return new SpreadsheetError(ErrorType.NUM);
  return value;
}

function bitwiseOp(
  left: number,
  right: number,
  op: (a: bigint, b: bigint) => bigint,
  ctx: MathEvalContext,
): CellValue {
  const leftValid = validateBitwiseOperand(left);
  if (isError(leftValid)) return leftValid;
  const rightValid = validateBitwiseOperand(right);
  if (isError(rightValid)) return rightValid;
  const result = op(BigInt(left), BigInt(right));
  return ctx.numeric.fromNumber(Number(result));
}

function bitwiseShift(
  number: number,
  shiftAmount: number,
  direction: "left" | "right",
  ctx: MathEvalContext,
): CellValue {
  const numValid = validateBitwiseOperand(number);
  if (isError(numValid)) return numValid;
  // shift_amount is a signed integer; truncate fractional part
  const shift = Math.trunc(shiftAmount);
  if (Math.abs(shift) > 53) return new SpreadsheetError(ErrorType.NUM);
  // A negative shift reverses direction
  let effectiveShift = shift;
  if (direction === "right") effectiveShift = -shift;
  const input = BigInt(numValid);
  const magnitude = BigInt(Math.abs(effectiveShift));
  const factor = 1n << magnitude;
  const result = effectiveShift >= 0
    ? input * factor
    : input / factor;
  if (result < 0n || result > BigInt(BITWISE_MAX)) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  return ctx.numeric.fromNumber(Number(result));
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
      const value = evaluate(args[0], ctx);
      return liftUnaryNumeric(value, ctx, (numeric) => ctx.numeric.abs(numeric));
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
      const value = evaluate(args[0], ctx);
      return liftUnaryApproxNumber(value, ctx, (approxValue) => {
        if (approxValue < -1 || approxValue > 1) return new SpreadsheetError(ErrorType.NUM);
        return toFiniteResult(Math.acos(approxValue), ctx);
      });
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
      const value = evaluate(args[0], ctx);
      return liftUnaryApproxNumber(value, ctx, (approxValue) => {
        if (approxValue < 1) return new SpreadsheetError(ErrorType.NUM);
        return toFiniteResult(Math.acosh(approxValue), ctx);
      });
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
      const value = evaluate(args[0], ctx);
      return liftUnaryApproxNumber(
        value,
        ctx,
        (approxValue) => toFiniteResult(Math.atan2(1, approxValue), ctx),
      );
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
      const value = evaluate(args[0], ctx);
      return liftUnaryApproxNumber(value, ctx, (approxValue) => {
        if (Math.abs(approxValue) <= 1) return new SpreadsheetError(ErrorType.NUM);
        return toFiniteResult(0.5 * Math.log((approxValue + 1) / (approxValue - 1)), ctx);
      });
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
      const value = evaluate(args[0], ctx);
      return liftUnaryApproxNumber(value, ctx, (approxValue) => {
        if (approxValue < -1 || approxValue > 1) return new SpreadsheetError(ErrorType.NUM);
        return toFiniteResult(Math.asin(approxValue), ctx);
      });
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
      const value = evaluate(args[0], ctx);
      return liftUnaryApproxNumber(
        value,
        ctx,
        (approxValue) => toFiniteResult(Math.asinh(approxValue), ctx),
      );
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
      const value = evaluate(args[0], ctx);
      return liftUnaryApproxNumber(
        value,
        ctx,
        (approxValue) => toFiniteResult(Math.atan(approxValue), ctx),
      );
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
      const x = evaluate(args[0], ctx);
      const y = evaluate(args[1], ctx);
      return liftBinaryApproxNumbers(x, y, ctx, (approxX, approxY) => {
        if (approxX === 0 && approxY === 0) return new SpreadsheetError(ErrorType.DIV0);
        return toFiniteResult(Math.atan2(approxY, approxX), ctx);
      });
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
      const value = evaluate(args[0], ctx);
      return liftUnaryApproxNumber(value, ctx, (approxValue) => {
        if (approxValue <= -1 || approxValue >= 1) return new SpreadsheetError(ErrorType.NUM);
        return toFiniteResult(Math.atanh(approxValue), ctx);
      });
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
      const angle = evaluate(args[0], ctx);
      return liftUnaryApproxNumber(
        angle,
        ctx,
        (approxAngle) => toFiniteResult((approxAngle * 180) / Math.PI, ctx),
      );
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
      const angle = evaluate(args[0], ctx);
      return liftUnaryApproxNumber(
        angle,
        ctx,
        (approxAngle) => toFiniteResult(Math.cos(approxAngle), ctx),
      );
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
      const value = evaluate(args[0], ctx);
      return liftUnaryApproxNumber(
        value,
        ctx,
        (approxValue) => toFiniteResult(Math.cosh(approxValue), ctx),
      );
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
      const angle = evaluate(args[0], ctx);
      return liftUnaryApproxNumber(angle, ctx, (approxAngle) => {
        if (Math.abs(approxAngle) >= RECIPROCAL_TRIG_MAX_ABS) return new SpreadsheetError(ErrorType.NUM);
        if (isNearMultipleOfPi(approxAngle)) return new SpreadsheetError(ErrorType.DIV0);
        return toFiniteResult(Math.cos(approxAngle) / Math.sin(approxAngle), ctx);
      });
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
      const value = evaluate(args[0], ctx);
      return liftUnaryApproxNumber(value, ctx, (approxValue) => {
        if (approxValue === 0) return new SpreadsheetError(ErrorType.DIV0);
        return toFiniteResult(1 / Math.tanh(approxValue), ctx);
      });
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
      const angle = evaluate(args[0], ctx);
      return liftUnaryApproxNumber(angle, ctx, (approxAngle) => {
        if (Math.abs(approxAngle) >= RECIPROCAL_TRIG_MAX_ABS) return new SpreadsheetError(ErrorType.NUM);
        if (isNearMultipleOfPi(approxAngle)) return new SpreadsheetError(ErrorType.DIV0);
        return toFiniteResult(1 / Math.sin(approxAngle), ctx);
      });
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
      const value = evaluate(args[0], ctx);
      return liftUnaryApproxNumber(value, ctx, (approxValue) => {
        if (approxValue === 0) return new SpreadsheetError(ErrorType.DIV0);
        return toFiniteResult(1 / Math.sinh(approxValue), ctx);
      });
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
      const exponent = evaluate(args[0], ctx);
      return liftUnaryApproxNumber(
        exponent,
        ctx,
        (approxExponent) => toFiniteResult(Math.exp(approxExponent), ctx),
      );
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
      const value = evaluate(args[0], ctx);
      return liftUnaryApproxNumber(value, ctx, (approxValue) => (
        toFiniteResult(roundAwayToParity(approxValue, 0), ctx)
      ));
    },
  },
  {
    id: "ceiling",
    canonicalName: "CEILING",
    category: "math",
    localizedNames: {
      en: ["CEILING"],
      fr: ["PLAFOND"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 2) return new SpreadsheetError(ErrorType.VALUE);
      const value = evaluate(args[0], ctx);
      const significance = evaluate(args[1], ctx);
      return liftBinaryApproxNumbers(value, significance, ctx, (approxValue, approxSignificance) => {
        if (isZeroish(approxValue) || isZeroish(approxSignificance)) return ctx.numeric.fromNumber(0);
        if (hasLegacyCeilingMixedSignError(approxValue, approxSignificance)) {
          return new SpreadsheetError(ErrorType.NUM);
        }
        return toFiniteResult(roundToMultiple(approxValue, approxSignificance, Math.ceil), ctx);
      });
    },
  },
  {
    id: "ceiling_math",
    canonicalName: "CEILING.MATH",
    category: "math",
    aliases: ["CEILING.MATHS"],
    localizedNames: {
      en: ["CEILING.MATH"],
      fr: ["PLAFOND.MATH"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length < 1 || args.length > 3) return new SpreadsheetError(ErrorType.VALUE);
      const value = evaluate(args[0], ctx);
      const significance = args.length >= 2
        ? evaluate(args[1], ctx)
        : ctx.numeric.fromNumber(1);
      const mode = args.length === 3
        ? evaluate(args[2], ctx)
        : ctx.numeric.fromNumber(0);
      return liftTernaryApproxNumbers(value, significance, mode, ctx, (approxValue, approxSignificance, approxMode) => (
        toFiniteResult(ceilingMath(approxValue, approxSignificance, approxMode), ctx)
      ));
    },
  },
  {
    id: "ceiling_precise",
    canonicalName: "CEILING.PRECISE",
    category: "math",
    localizedNames: {
      en: ["CEILING.PRECISE"],
      fr: ["PLAFOND.PRECIS"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length < 1 || args.length > 2) return new SpreadsheetError(ErrorType.VALUE);
      const value = evaluate(args[0], ctx);
      const significance = args.length === 2
        ? evaluate(args[1], ctx)
        : ctx.numeric.fromNumber(1);
      return liftBinaryApproxNumbers(value, significance, ctx, (approxValue, approxSignificance) => (
        toFiniteResult(preciseCeiling(approxValue, approxSignificance), ctx)
      ));
    },
  },
  {
    id: "iso_ceiling",
    canonicalName: "ISO.CEILING",
    category: "math",
    localizedNames: {
      en: ["ISO.CEILING"],
      fr: ["ISO.PLAFOND"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length < 1 || args.length > 2) return new SpreadsheetError(ErrorType.VALUE);
      const value = evaluate(args[0], ctx);
      const significance = args.length === 2
        ? evaluate(args[1], ctx)
        : ctx.numeric.fromNumber(1);
      return liftBinaryApproxNumbers(value, significance, ctx, (approxValue, approxSignificance) => (
        toFiniteResult(preciseCeiling(approxValue, approxSignificance), ctx)
      ));
    },
  },
  {
    id: "floor",
    canonicalName: "FLOOR",
    category: "math",
    localizedNames: {
      en: ["FLOOR"],
      fr: ["PLANCHER"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 2) return new SpreadsheetError(ErrorType.VALUE);
      const value = evaluate(args[0], ctx);
      const significance = evaluate(args[1], ctx);
      return liftBinaryApproxNumbers(value, significance, ctx, (approxValue, approxSignificance) => {
        if (isZeroish(approxValue) || isZeroish(approxSignificance)) return ctx.numeric.fromNumber(0);
        if (approxValue > 0 && approxSignificance < 0) return new SpreadsheetError(ErrorType.NUM);
        return toFiniteResult(roundToMultiple(approxValue, approxSignificance, Math.floor), ctx);
      });
    },
  },
  {
    id: "floor_math",
    canonicalName: "FLOOR.MATH",
    category: "math",
    localizedNames: {
      en: ["FLOOR.MATH"],
      fr: ["PLANCHER.MATH"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length < 1 || args.length > 3) return new SpreadsheetError(ErrorType.VALUE);
      const value = evaluate(args[0], ctx);
      const significance = args.length >= 2
        ? evaluate(args[1], ctx)
        : ctx.numeric.fromNumber(1);
      const mode = args.length === 3
        ? evaluate(args[2], ctx)
        : ctx.numeric.fromNumber(0);
      return liftTernaryApproxNumbers(value, significance, mode, ctx, (approxValue, approxSignificance, approxMode) => (
        toFiniteResult(floorMath(approxValue, approxSignificance, approxMode), ctx)
      ));
    },
  },
  {
    id: "floor_precise",
    canonicalName: "FLOOR.PRECISE",
    category: "math",
    localizedNames: {
      en: ["FLOOR.PRECISE"],
      fr: ["PLANCHER.PRECIS"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length < 1 || args.length > 2) return new SpreadsheetError(ErrorType.VALUE);
      const value = evaluate(args[0], ctx);
      const significance = args.length === 2
        ? evaluate(args[1], ctx)
        : ctx.numeric.fromNumber(1);
      return liftBinaryApproxNumbers(value, significance, ctx, (approxValue, approxSignificance) => (
        toFiniteResult(preciseFloor(approxValue, approxSignificance), ctx)
      ));
    },
  },
  {
    id: "mround",
    canonicalName: "MROUND",
    category: "math",
    localizedNames: {
      en: ["MROUND"],
      fr: ["ARRONDI.AU.MULTIPLE"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 2) return new SpreadsheetError(ErrorType.VALUE);
      const value = evaluate(args[0], ctx);
      const multiple = evaluate(args[1], ctx);
      return liftBinaryApproxNumbers(value, multiple, ctx, (approxValue, approxMultiple) => {
        // Zero multiple is a domain error in Excel (#NUM!), not a silent zero.
        if (isZeroish(approxMultiple)) return new SpreadsheetError(ErrorType.NUM);
        if (isZeroish(approxValue)) return ctx.numeric.fromNumber(0);
        if (approxValue * approxMultiple < 0) return new SpreadsheetError(ErrorType.NUM);
        const absMultiple = Math.abs(approxMultiple);
        return toFiniteResult(roundHalfAwayFromZero(approxValue / absMultiple) * absMultiple, ctx);
      });
    },
  },
  {
    id: "fact",
    canonicalName: "FACT",
    category: "math",
    localizedNames: {
      en: ["FACT"],
      fr: ["FACT"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = evaluate(args[0], ctx);
      return liftUnary(value, (cell) => {
        const truncated = getScalarNonNegativeTruncatedArg(cell, ctx);
        if (isError(truncated)) return truncated;
        return toFiniteResult(factorial(truncated), ctx);
      });
    },
  },
  {
    id: "factdouble",
    canonicalName: "FACTDOUBLE",
    category: "math",
    localizedNames: {
      en: ["FACTDOUBLE"],
      fr: ["FACTDOUBLE"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = evaluate(args[0], ctx);
      return liftUnary(value, (cell) => {
        const truncated = getScalarNonNegativeTruncatedArg(cell, ctx);
        if (isError(truncated)) return truncated;
        return toFiniteResult(doubleFactorial(truncated), ctx);
      });
    },
  },
  {
    id: "combin",
    canonicalName: "COMBIN",
    category: "math",
    localizedNames: {
      en: ["COMBIN"],
      fr: ["COMBIN"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 2) return new SpreadsheetError(ErrorType.VALUE);
      const number = evaluate(args[0], ctx);
      const chosen = evaluate(args[1], ctx);
      return liftBinary(number, chosen, (numberCell, chosenCell) => {
        const truncatedNumber = getScalarNonNegativeTruncatedArg(numberCell, ctx);
        if (isError(truncatedNumber)) return truncatedNumber;
        const truncatedChosen = getScalarNonNegativeTruncatedArg(chosenCell, ctx);
        if (isError(truncatedChosen)) return truncatedChosen;
        if (truncatedNumber < truncatedChosen) {
          return new SpreadsheetError(ErrorType.NUM);
        }
        return toFiniteResult(combinations(truncatedNumber, truncatedChosen), ctx);
      });
    },
  },
  {
    id: "combina",
    canonicalName: "COMBINA",
    category: "math",
    localizedNames: {
      en: ["COMBINA"],
      fr: ["COMBINA"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 2) return new SpreadsheetError(ErrorType.VALUE);
      const number = evaluate(args[0], ctx);
      const chosen = evaluate(args[1], ctx);
      return liftBinary(number, chosen, (numberCell, chosenCell) => {
        const truncatedNumber = getScalarTruncatedArg(numberCell, ctx);
        if (isError(truncatedNumber)) return truncatedNumber;
        const truncatedChosen = getScalarTruncatedArg(chosenCell, ctx);
        if (isError(truncatedChosen)) return truncatedChosen;
        if (truncatedNumber < 0 || truncatedChosen < 0 || truncatedNumber < truncatedChosen) {
          return new SpreadsheetError(ErrorType.NUM);
        }
        if (truncatedNumber === 0 && truncatedChosen === 0) {
          return ctx.numeric.fromNumber(1);
        }
        return toFiniteResult(combinations(truncatedNumber + truncatedChosen - 1, truncatedChosen), ctx);
      });
    },
  },
  {
    id: "permut",
    canonicalName: "PERMUT",
    category: "math",
    localizedNames: {
      en: ["PERMUT"],
      fr: ["PERMUT"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 2) return new SpreadsheetError(ErrorType.VALUE);
      const number = evaluate(args[0], ctx);
      const chosen = evaluate(args[1], ctx);
      return liftBinary(number, chosen, (numberCell, chosenCell) => {
        const truncatedNumber = getScalarTruncatedArg(numberCell, ctx);
        if (isError(truncatedNumber)) return truncatedNumber;
        const truncatedChosen = getScalarTruncatedArg(chosenCell, ctx);
        if (isError(truncatedChosen)) return truncatedChosen;
        if (truncatedNumber <= 0 || truncatedChosen < 0 || truncatedNumber < truncatedChosen) {
          return new SpreadsheetError(ErrorType.NUM);
        }
        return toFiniteResult(permutations(truncatedNumber, truncatedChosen), ctx);
      });
    },
  },
  {
    id: "permutationa",
    canonicalName: "PERMUTATIONA",
    category: "math",
    localizedNames: {
      en: ["PERMUTATIONA"],
      fr: ["PERMUTATIONA"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 2) return new SpreadsheetError(ErrorType.VALUE);
      const number = evaluate(args[0], ctx);
      const chosen = evaluate(args[1], ctx);
      return liftBinary(number, chosen, (numberCell, chosenCell) => {
        const truncatedNumber = getScalarTruncatedArg(numberCell, ctx);
        if (isError(truncatedNumber)) return truncatedNumber;
        const truncatedChosen = getScalarTruncatedArg(chosenCell, ctx);
        if (isError(truncatedChosen)) return truncatedChosen;
        if (truncatedNumber < 0 || truncatedChosen < 0 || (truncatedNumber === 0 && truncatedChosen > 0)) {
          return new SpreadsheetError(ErrorType.NUM);
        }
        return toFiniteResult(Math.pow(truncatedNumber, truncatedChosen), ctx);
      });
    },
  },
  {
    id: "gcd",
    canonicalName: "GCD",
    category: "math",
    localizedNames: {
      en: ["GCD"],
      fr: ["PGCD"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length < 1) return new SpreadsheetError(ErrorType.VALUE);
      const values = collectIntegerArgs(args, ctx, evaluate);
      if (isError(values)) return values;
      let result = 0;
      for (const value of values) {
        if (value < 0) return new SpreadsheetError(ErrorType.NUM);
        result = greatestCommonDivisor(result, value);
      }
      return ctx.numeric.fromNumber(result);
    },
  },
  {
    id: "lcm",
    canonicalName: "LCM",
    category: "math",
    localizedNames: {
      en: ["LCM"],
      fr: ["PPCM"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length < 1) return new SpreadsheetError(ErrorType.VALUE);
      const values = collectIntegerArgs(args, ctx, evaluate);
      if (isError(values)) return values;
      if (values.length === 0) return ctx.numeric.fromNumber(0);
      let result = 1;
      for (const value of values) {
        if (value < 0) return new SpreadsheetError(ErrorType.NUM);
        result = leastCommonMultiple(result, value);
        if (!Number.isSafeInteger(result) || result >= 2 ** 53) {
          return new SpreadsheetError(ErrorType.NUM);
        }
      }
      return ctx.numeric.fromNumber(result);
    },
  },
  {
    id: "multinomial",
    canonicalName: "MULTINOMIAL",
    category: "math",
    localizedNames: {
      en: ["MULTINOMIAL"],
      fr: ["MULTINOMIALE"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length < 1) return new SpreadsheetError(ErrorType.VALUE);
      const values = collectIntegerArgs(args, ctx, evaluate);
      if (isError(values)) return values;
      for (const value of values) {
        if (value < 0) return new SpreadsheetError(ErrorType.NUM);
      }
      return toFiniteResult(multinomial(values), ctx);
    },
  },
  {
    id: "seriessum",
    canonicalName: "SERIESSUM",
    category: "math",
    localizedNames: {
      en: ["SERIESSUM"],
      fr: ["SOMME.SERIES"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 4) return new SpreadsheetError(ErrorType.VALUE);
      const x = getApproxNumberArg(args, 0, ctx, evaluate);
      if (isError(x)) return x;
      const initialPower = getApproxNumberArg(args, 1, ctx, evaluate);
      if (isError(initialPower)) return initialPower;
      const step = getApproxNumberArg(args, 2, ctx, evaluate);
      if (isError(step)) return step;
      const coefficients = collectSeriesCoefficients(args[3], ctx, evaluate);
      if (isError(coefficients)) return coefficients;

      let result = 0;
      for (let index = 0; index < coefficients.length; index += 1) {
        result += coefficients[index] * Math.pow(x, initialPower + (step * index));
      }
      return toFiniteResult(result, ctx);
    },
  },
  {
    id: "sumsq",
    canonicalName: "SUMSQ",
    category: "math",
    localizedNames: {
      en: ["SUMSQ"],
      fr: ["SOMME.CARRES"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length < 1) return new SpreadsheetError(ErrorType.VALUE);
      const result = sumSquaresFromArgs(args, ctx, evaluate);
      if (isError(result)) return result;
      return toFiniteResult(result, ctx);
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
      const value = evaluate(args[0], ctx);
      const digits = args.length === 2
        ? evaluate(args[1], ctx)
        : ctx.numeric.fromNumber(0);
      return liftBinaryNumericAndDigits(
        value,
        digits,
        ctx,
        (numeric, digitCount) => ctx.numeric.round(numeric, digitCount),
      );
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
      const value = evaluate(args[0], ctx);
      const digits = evaluate(args[1], ctx);
      return liftBinaryApproxNumberAndDigits(
        value,
        digits,
        ctx,
        (approxValue, digitCount) => toFiniteResult(roundTowardZero(approxValue, digitCount), ctx),
      );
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
      const value = evaluate(args[0], ctx);
      const digits = evaluate(args[1], ctx);
      return liftBinaryApproxNumberAndDigits(
        value,
        digits,
        ctx,
        (approxValue, digitCount) => toFiniteResult(roundAwayFromZero(approxValue, digitCount), ctx),
      );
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
      const value = evaluate(args[0], ctx);
      return liftUnaryApproxNumber(value, ctx, (approxValue) => {
        if (approxValue <= 0) return new SpreadsheetError(ErrorType.NUM);
        return toFiniteResult(Math.log(approxValue), ctx);
      });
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
      const value = evaluate(args[0], ctx);
      const base = args.length === 2
        ? evaluate(args[1], ctx)
        : ctx.numeric.fromNumber(10);
      return liftBinaryApproxNumbers(value, base, ctx, (approxValue, approxBase) => {
        if (approxValue <= 0 || approxBase <= 0) return new SpreadsheetError(ErrorType.NUM);
        if (approxBase === 1) return new SpreadsheetError(ErrorType.DIV0);
        return toFiniteResult(Math.log(approxValue) / Math.log(approxBase), ctx);
      });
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
      const value = evaluate(args[0], ctx);
      return liftUnaryApproxNumber(value, ctx, (approxValue) => {
        if (approxValue <= 0) return new SpreadsheetError(ErrorType.NUM);
        return toFiniteResult(Math.log10(approxValue), ctx);
      });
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
      const value = evaluate(args[0], ctx);
      return liftUnaryNumeric(value, ctx, (numeric) => ctx.numeric.floor(numeric));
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
      const dividend = evaluate(args[0], ctx);
      const divisor = evaluate(args[1], ctx);
      return liftBinaryNumeric(dividend, divisor, ctx, (dividendValue, divisorValue) => {
        if (ctx.numeric.isZero(divisorValue)) return new SpreadsheetError(ErrorType.DIV0);
        return ctx.numeric.mod(dividendValue, divisorValue);
      });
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
    id: "rand",
    canonicalName: "RAND",
    category: "math",
    volatile: true,
    localizedNames: {
      en: ["RAND"],
      fr: ["ALEA"],
    },
    impl: (args, ctx) => {
      if (args.length !== 0) return new SpreadsheetError(ErrorType.VALUE);
      return ctx.numeric.fromNumber(Math.random());
    },
  },
  {
    id: "randbetween",
    canonicalName: "RANDBETWEEN",
    category: "math",
    volatile: true,
    localizedNames: {
      en: ["RANDBETWEEN"],
      fr: ["ALEA.ENTRE.BORNES"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 2) return new SpreadsheetError(ErrorType.VALUE);
      const low = evaluate(args[0], ctx);
      const high = evaluate(args[1], ctx);
      return liftBinaryApproxNumbers(low, high, ctx, (approxLow, approxHigh) => {
        const min = Math.ceil(normalizeNearInteger(approxLow));
        const max = Math.floor(normalizeNearInteger(approxHigh));
        if (!Number.isFinite(min) || !Number.isFinite(max)) {
          return new SpreadsheetError(ErrorType.NUM);
        }
        if (Math.abs(min) > MAX_RANDOM_INTEGER || Math.abs(max) > MAX_RANDOM_INTEGER || min > max) {
          return new SpreadsheetError(ErrorType.NUM);
        }

        const span = max - min + 1;
        return ctx.numeric.fromNumber(min + Math.floor(Math.random() * span));
      });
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
      const base = evaluate(args[0], ctx);
      const exp = evaluate(args[1], ctx);
      return liftBinaryNumeric(base, exp, ctx, (baseValue, exponentValue) => (
        ctx.numeric.pow(baseValue, exponentValue)
      ));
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
      const angle = evaluate(args[0], ctx);
      return liftUnaryApproxNumber(
        angle,
        ctx,
        (approxAngle) => toFiniteResult((approxAngle * Math.PI) / 180, ctx),
      );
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
      const angle = evaluate(args[0], ctx);
      return liftUnaryApproxNumber(angle, ctx, (approxAngle) => {
        if (Math.abs(approxAngle) >= RECIPROCAL_TRIG_MAX_ABS) return new SpreadsheetError(ErrorType.NUM);
        if (isNearOddHalfMultipleOfPi(approxAngle)) return new SpreadsheetError(ErrorType.DIV0);
        return toFiniteResult(1 / Math.cos(approxAngle), ctx);
      });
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
      const value = evaluate(args[0], ctx);
      return liftUnaryApproxNumber(
        value,
        ctx,
        (approxValue) => toFiniteResult(1 / Math.cosh(approxValue), ctx),
      );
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
      const angle = evaluate(args[0], ctx);
      return liftUnaryApproxNumber(
        angle,
        ctx,
        (approxAngle) => toFiniteResult(Math.sin(approxAngle), ctx),
      );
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
      const value = evaluate(args[0], ctx);
      return liftUnaryApproxNumber(
        value,
        ctx,
        (approxValue) => toFiniteResult(Math.sinh(approxValue), ctx),
      );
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
      const value = evaluate(args[0], ctx);
      return liftUnaryNumeric(value, ctx, (numeric) => {
        const comparison = ctx.numeric.compare(numeric, ctx.numeric.fromNumber(0));
        return ctx.numeric.fromNumber(comparison);
      });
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
      const value = evaluate(args[0], ctx);
      return liftUnaryApproxNumber(value, ctx, (approxValue) => {
        if (approxValue < 0) return new SpreadsheetError(ErrorType.NUM);
        return toFiniteResult(Math.sqrt(approxValue), ctx);
      });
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
      const value = evaluate(args[0], ctx);
      return liftUnaryApproxNumber(value, ctx, (approxValue) => {
        if (approxValue < 0) return new SpreadsheetError(ErrorType.NUM);
        return toFiniteResult(Math.sqrt(approxValue * Math.PI), ctx);
      });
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
      const angle = evaluate(args[0], ctx);
      return liftUnaryApproxNumber(
        angle,
        ctx,
        (approxAngle) => toFiniteResult(Math.tan(approxAngle), ctx),
      );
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
      const value = evaluate(args[0], ctx);
      return liftUnaryApproxNumber(
        value,
        ctx,
        (approxValue) => toFiniteResult(Math.tanh(approxValue), ctx),
      );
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
      const value = evaluate(args[0], ctx);
      const digits = args.length === 2
        ? evaluate(args[1], ctx)
        : ctx.numeric.fromNumber(0);
      return liftBinaryApproxNumberAndDigits(
        value,
        digits,
        ctx,
        (approxValue, digitCount) => toFiniteResult(roundTowardZero(approxValue, digitCount), ctx),
      );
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
      const numerator = evaluate(args[0], ctx);
      const denominator = evaluate(args[1], ctx);
      return liftBinaryApproxNumbers(numerator, denominator, ctx, (approxNumerator, approxDenominator) => {
        if (approxDenominator === 0) return new SpreadsheetError(ErrorType.DIV0);
        return toFiniteResult(Math.trunc(normalizeNearInteger(approxNumerator / approxDenominator)), ctx);
      });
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
      const value = evaluate(args[0], ctx);
      return liftUnaryApproxNumber(value, ctx, (approxValue) => (
        toFiniteResult(roundAwayToParity(approxValue, 1), ctx)
      ));
    },
  },
  // ── Bitwise functions ──────────────────────────────────────────────────────
  {
    id: "bitand",
    canonicalName: "BITAND",
    category: "math",
    localizedNames: {
      en: ["BITAND"],
      fr: ["BITAND"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 2) return new SpreadsheetError(ErrorType.VALUE);
      const left = evaluate(args[0], ctx);
      const right = evaluate(args[1], ctx);
      return liftBinaryApproxNumbers(left, right, ctx, (leftValue, rightValue) => (
        bitwiseOp(leftValue, rightValue, (a, b) => a & b, ctx)
      ));
    },
  },
  {
    id: "bitor",
    canonicalName: "BITOR",
    category: "math",
    localizedNames: {
      en: ["BITOR"],
      fr: ["BITOR"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 2) return new SpreadsheetError(ErrorType.VALUE);
      const left = evaluate(args[0], ctx);
      const right = evaluate(args[1], ctx);
      return liftBinaryApproxNumbers(left, right, ctx, (leftValue, rightValue) => (
        bitwiseOp(leftValue, rightValue, (a, b) => a | b, ctx)
      ));
    },
  },
  {
    id: "bitxor",
    canonicalName: "BITXOR",
    category: "math",
    localizedNames: {
      en: ["BITXOR"],
      fr: ["BITXOR"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 2) return new SpreadsheetError(ErrorType.VALUE);
      const left = evaluate(args[0], ctx);
      const right = evaluate(args[1], ctx);
      return liftBinaryApproxNumbers(left, right, ctx, (leftValue, rightValue) => (
        bitwiseOp(leftValue, rightValue, (a, b) => a ^ b, ctx)
      ));
    },
  },
  {
    id: "bitlshift",
    canonicalName: "BITLSHIFT",
    category: "math",
    localizedNames: {
      en: ["BITLSHIFT"],
      fr: ["BITLSHIFT"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 2) return new SpreadsheetError(ErrorType.VALUE);
      const number = evaluate(args[0], ctx);
      const shiftAmount = evaluate(args[1], ctx);
      return liftBinaryApproxNumbers(number, shiftAmount, ctx, (numberValue, shiftAmountValue) => (
        bitwiseShift(numberValue, shiftAmountValue, "left", ctx)
      ));
    },
  },
  {
    id: "bitrshift",
    canonicalName: "BITRSHIFT",
    category: "math",
    localizedNames: {
      en: ["BITRSHIFT"],
      fr: ["BITRSHIFT"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 2) return new SpreadsheetError(ErrorType.VALUE);
      const number = evaluate(args[0], ctx);
      const shiftAmount = evaluate(args[1], ctx);
      return liftBinaryApproxNumbers(number, shiftAmount, ctx, (numberValue, shiftAmountValue) => (
        bitwiseShift(numberValue, shiftAmountValue, "right", ctx)
      ));
    },
  },
  // ── Step / comparison functions ────────────────────────────────────────────
  {
    id: "delta",
    canonicalName: "DELTA",
    category: "math",
    localizedNames: {
      en: ["DELTA"],
      fr: ["DELTA"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length < 1 || args.length > 2) return new SpreadsheetError(ErrorType.VALUE);
      const number1 = evaluate(args[0], ctx);
      const number2 = args.length === 2
        ? evaluate(args[1], ctx)
        : ctx.numeric.fromNumber(0);
      return liftBinaryApproxNumbers(number1, number2, ctx, (number1Value, number2Value) => (
        ctx.numeric.fromNumber(number1Value === number2Value ? 1 : 0)
      ));
    },
  },
  {
    id: "gestep",
    canonicalName: "GESTEP",
    category: "math",
    localizedNames: {
      en: ["GESTEP"],
      fr: ["GESTEP"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length < 1 || args.length > 2) return new SpreadsheetError(ErrorType.VALUE);
      const number = evaluate(args[0], ctx);
      const step = args.length === 2
        ? evaluate(args[1], ctx)
        : ctx.numeric.fromNumber(0);
      return liftBinaryApproxNumbers(number, step, ctx, (numberValue, stepValue) => (
        ctx.numeric.fromNumber(numberValue >= stepValue ? 1 : 0)
      ));
    },
  },
];
