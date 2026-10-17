import {isCellCoordinate} from "@msheet/core/cell-address";
import type { CellValue } from "@msheet/core/types";
import type {
  FormulaFunctionDefinition,
  FormulaFunctionParameter,
} from "@msheet/formula/function-definition";
import { SpreadsheetError, ErrorType, isError } from "@msheet/core/errors";
import { liftTernary } from "@msheet/formula/array-lifting";
import { coerceScalarToNumeric, coerceToNumeric } from "@msheet/formula/coercion";
import { defineVectorizedFormulaFunction } from "@msheet/formula/function-runner";
import { isNumericValue, type NumericValue } from "@msheet/core/numeric";
import { collectNumbers } from "@msheet/formula/function-groups/shared";
import { isArrayLikeValue, type FormulaResult } from "@msheet/formula/reference-value";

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
// Excel documents that the reciprocal trig helpers require |number| < 2^27.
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
  }, { resources: ctx.resources });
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
  const result = evaluate(arg, ctx);
  if (isError(result)) return result;

  if (!isArrayLikeValue(result)) {
    const value = coerceToNumeric(result, ctx.numeric);
    if (isError(value)) return value;
    return [ctx.numeric.toApproxNumber(value)];
  }

  const values = result.values;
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
      if (!isCellCoordinate(arg.start.row, arg.start.col) || !isCellCoordinate(arg.end.row, arg.end.col)) return new SpreadsheetError(ErrorType.REF);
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

type MathFunctionBase = Omit<FormulaFunctionDefinition, "impl" | "parameters" | "compiledCall">;

function defineVectorizedMathFunction(
  definition: MathFunctionBase & {
    parameters?: readonly FormulaFunctionParameter[];
  },
  implementation: (
    args: readonly (CellValue | NumericValue | number)[],
    ctx: MathEvalContext,
  ) => CellValue,
  compiledCall = false,
): FormulaFunctionDefinition {
  return defineVectorizedFormulaFunction<MathEvalContext>(definition, implementation, {compiledCall});
}

function mergeSignatureIds(
  parameters: readonly FormulaFunctionParameter[],
  signatureIds: readonly string[],
): FormulaFunctionParameter[] {
  return parameters.map((parameter, index) => ({
    ...parameter,
    signatureId: parameter.signatureId ?? signatureIds[index],
  }));
}

function defineUnaryNumericMathFunction(
  definition: MathFunctionBase,
  implementation: (value: NumericValue, ctx: MathEvalContext) => CellValue,
  compiledCall = false,
): FormulaFunctionDefinition {
  return defineVectorizedMathFunction(
    {
      ...definition,
      parameters: [{ kind: "numeric", signatureId: "number" }],
    },
    ([value], ctx) => implementation(value as NumericValue, ctx),
    compiledCall,
  );
}

function defineUnaryApproxMathFunction(
  definition: MathFunctionBase,
  implementation: (value: number, ctx: MathEvalContext) => CellValue,
  compiledCall = false,
): FormulaFunctionDefinition {
  return defineVectorizedMathFunction(
    {
      ...definition,
      parameters: [{ kind: "approx-number", signatureId: "number" }],
    },
    ([value], ctx) => implementation(value as number, ctx),
    compiledCall,
  );
}

function defineUnaryNonNegativeTruncatedMathFunction(
  definition: MathFunctionBase,
  implementation: (value: number, ctx: MathEvalContext) => CellValue,
): FormulaFunctionDefinition {
  return defineVectorizedMathFunction(
    {
      ...definition,
      parameters: [{ kind: "non-negative-truncated", signatureId: "number" }],
    },
    ([value], ctx) => implementation(value as number, ctx),
  );
}

function defineBinaryNumericMathFunction(
  definition: MathFunctionBase,
  implementation: (left: NumericValue, right: NumericValue, ctx: MathEvalContext) => CellValue,
  compiledCall = false,
): FormulaFunctionDefinition {
  return defineVectorizedMathFunction(
    {
      ...definition,
      parameters: [{ kind: "numeric" }, { kind: "numeric" }],
    },
    ([left, right], ctx) => implementation(left as NumericValue, right as NumericValue, ctx),
    compiledCall,
  );
}

function defineBinaryApproxMathFunction(
  definition: MathFunctionBase & {
    parameters?: readonly FormulaFunctionParameter[];
  },
  implementation: (left: number, right: number, ctx: MathEvalContext) => CellValue,
): FormulaFunctionDefinition {
  return defineVectorizedMathFunction(
    {
      ...definition,
      parameters: definition.parameters ?? [
        { kind: "approx-number" },
        { kind: "approx-number" },
      ],
    },
    ([left, right], ctx) => implementation(left as number, right as number, ctx),
  );
}

function defineTernaryApproxMathFunction(
  definition: MathFunctionBase & {
    parameters?: readonly FormulaFunctionParameter[];
  },
  implementation: (
    first: number,
    second: number,
    third: number,
    ctx: MathEvalContext,
  ) => CellValue,
): FormulaFunctionDefinition {
  return defineVectorizedMathFunction(
    {
      ...definition,
      parameters: definition.parameters ?? [
        { kind: "approx-number" },
        { kind: "approx-number" },
        { kind: "approx-number" },
      ],
    },
    ([first, second, third], ctx) => implementation(
      first as number,
      second as number,
      third as number,
      ctx,
    ),
  );
}

function defineBinaryApproxDigitsMathFunction(
  definition: MathFunctionBase & {
    parameters?: readonly FormulaFunctionParameter[];
  },
  implementation: (value: number, digits: number, ctx: MathEvalContext) => CellValue,
): FormulaFunctionDefinition {
  return defineVectorizedMathFunction(
    {
      ...definition,
      parameters: definition.parameters
        ? mergeSignatureIds(definition.parameters, ["number", "num_digits"])
        : [
            { kind: "approx-number", signatureId: "number" },
            { kind: "count", signatureId: "num_digits" },
          ],
    },
    ([value, digits], ctx) => implementation(value as number, digits as number, ctx),
  );
}

function defineBinaryNumericDigitsMathFunction(
  definition: MathFunctionBase & {
    parameters?: readonly FormulaFunctionParameter[];
  },
  implementation: (value: NumericValue, digits: number, ctx: MathEvalContext) => CellValue,
  compiledCall = false,
): FormulaFunctionDefinition {
  return defineVectorizedMathFunction(
    {
      ...definition,
      parameters: definition.parameters
        ? mergeSignatureIds(definition.parameters, ["number", "num_digits"])
        : [
            { kind: "numeric", signatureId: "number" },
            { kind: "count", signatureId: "num_digits" },
          ],
    },
    ([value, digits], ctx) => implementation(value as NumericValue, digits as number, ctx),
    compiledCall,
  );
}

export const MATH_FUNCTIONS: FormulaFunctionDefinition[] = [
  defineUnaryNumericMathFunction(
    {
      id: "abs",
      canonicalName: "ABS",
      category: "math",
    },
    (numeric, ctx) => ctx.numeric.abs(numeric),
    true,
  ),
  defineUnaryApproxMathFunction(
    {
      id: "acos",
      canonicalName: "ACOS",
      category: "math",
    },
    (approxValue, ctx) => {
      if (approxValue < -1 || approxValue > 1) return new SpreadsheetError(ErrorType.NUM);
      return toFiniteResult(Math.acos(approxValue), ctx);
    },
  ),
  defineUnaryApproxMathFunction(
    {
      id: "acosh",
      canonicalName: "ACOSH",
      category: "math",
    },
    (approxValue, ctx) => {
      if (approxValue < 1) return new SpreadsheetError(ErrorType.NUM);
      return toFiniteResult(Math.acosh(approxValue), ctx);
    },
  ),
  defineUnaryApproxMathFunction(
    {
      id: "acot",
      canonicalName: "ACOT",
      category: "math",
    },
    (approxValue, ctx) => toFiniteResult(Math.atan2(1, approxValue), ctx),
  ),
  defineUnaryApproxMathFunction(
    {
      id: "acoth",
      canonicalName: "ACOTH",
      category: "math",
    },
    (approxValue, ctx) => {
      if (Math.abs(approxValue) <= 1) return new SpreadsheetError(ErrorType.NUM);
      return toFiniteResult(0.5 * Math.log((approxValue + 1) / (approxValue - 1)), ctx);
    },
  ),
  defineUnaryApproxMathFunction(
    {
      id: "asin",
      canonicalName: "ASIN",
      category: "math",
    },
    (approxValue, ctx) => {
      if (approxValue < -1 || approxValue > 1) return new SpreadsheetError(ErrorType.NUM);
      return toFiniteResult(Math.asin(approxValue), ctx);
    },
  ),
  defineUnaryApproxMathFunction(
    {
      id: "asinh",
      canonicalName: "ASINH",
      category: "math",
    },
    (approxValue, ctx) => toFiniteResult(Math.asinh(approxValue), ctx),
  ),
  defineUnaryApproxMathFunction(
    {
      id: "atan",
      canonicalName: "ATAN",
      category: "math",
    },
    (approxValue, ctx) => toFiniteResult(Math.atan(approxValue), ctx),
  ),
  defineBinaryApproxMathFunction(
    {
      id: "atan2",
      canonicalName: "ATAN2",
      category: "math",
    },
    (approxX, approxY, ctx) => {
      if (approxX === 0 && approxY === 0) return new SpreadsheetError(ErrorType.DIV0);
      return toFiniteResult(Math.atan2(approxY, approxX), ctx);
    },
  ),
  defineUnaryApproxMathFunction(
    {
      id: "atanh",
      canonicalName: "ATANH",
      category: "math",
    },
    (approxValue, ctx) => {
      if (approxValue <= -1 || approxValue >= 1) return new SpreadsheetError(ErrorType.NUM);
      return toFiniteResult(Math.atanh(approxValue), ctx);
    },
  ),
  defineUnaryApproxMathFunction(
    {
      id: "degrees",
      canonicalName: "DEGREES",
      category: "math",
    },
    (approxAngle, ctx) => toFiniteResult((approxAngle * 180) / Math.PI, ctx),
  ),
  defineUnaryApproxMathFunction(
    {
      id: "cos",
      canonicalName: "COS",
      category: "math",
    },
    (approxAngle, ctx) => toFiniteResult(Math.cos(approxAngle), ctx),
  ),
  defineUnaryApproxMathFunction(
    {
      id: "cosh",
      canonicalName: "COSH",
      category: "math",
    },
    (approxValue, ctx) => toFiniteResult(Math.cosh(approxValue), ctx),
  ),
  defineUnaryApproxMathFunction(
    {
      id: "cot",
      canonicalName: "COT",
      category: "math",
    },
    (approxAngle, ctx) => {
      if (Math.abs(approxAngle) >= RECIPROCAL_TRIG_MAX_ABS) return new SpreadsheetError(ErrorType.NUM);
      if (isNearMultipleOfPi(approxAngle)) return new SpreadsheetError(ErrorType.DIV0);
      return toFiniteResult(Math.cos(approxAngle) / Math.sin(approxAngle), ctx);
    },
  ),
  defineUnaryApproxMathFunction(
    {
      id: "coth",
      canonicalName: "COTH",
      category: "math",
    },
    (approxValue, ctx) => {
      if (Math.abs(approxValue) >= RECIPROCAL_TRIG_MAX_ABS) return new SpreadsheetError(ErrorType.NUM);
      if (approxValue === 0) return new SpreadsheetError(ErrorType.DIV0);
      return toFiniteResult(1 / Math.tanh(approxValue), ctx);
    },
  ),
  defineUnaryApproxMathFunction(
    {
      id: "csc",
      canonicalName: "CSC",
      category: "math",
    },
    (approxAngle, ctx) => {
      if (Math.abs(approxAngle) >= RECIPROCAL_TRIG_MAX_ABS) return new SpreadsheetError(ErrorType.NUM);
      if (isNearMultipleOfPi(approxAngle)) return new SpreadsheetError(ErrorType.DIV0);
      return toFiniteResult(1 / Math.sin(approxAngle), ctx);
    },
  ),
  defineUnaryApproxMathFunction(
    {
      id: "csch",
      canonicalName: "CSCH",
      category: "math",
    },
    (approxValue, ctx) => {
      if (Math.abs(approxValue) >= RECIPROCAL_TRIG_MAX_ABS) return new SpreadsheetError(ErrorType.NUM);
      if (approxValue === 0) return new SpreadsheetError(ErrorType.DIV0);
      return toFiniteResult(1 / Math.sinh(approxValue), ctx);
    },
  ),
  defineUnaryApproxMathFunction(
    {
      id: "exp",
      canonicalName: "EXP",
      category: "math",
    },
    (approxExponent, ctx) => toFiniteResult(Math.exp(approxExponent), ctx),
  ),
  defineUnaryApproxMathFunction(
    {
      id: "even",
      canonicalName: "EVEN",
      category: "math",
    },
    (approxValue, ctx) => toFiniteResult(roundAwayToParity(approxValue, 0), ctx),
  ),
  defineBinaryApproxMathFunction(
    {
      id: "ceiling",
      canonicalName: "CEILING",
      category: "math",
    },
    (approxValue, approxSignificance, ctx) => {
      if (isZeroish(approxValue) || isZeroish(approxSignificance)) return ctx.numeric.fromNumber(0);
      if (hasLegacyCeilingMixedSignError(approxValue, approxSignificance)) {
        return new SpreadsheetError(ErrorType.NUM);
      }
      return toFiniteResult(roundToMultiple(approxValue, approxSignificance, Math.ceil), ctx);
    },
  ),
  defineTernaryApproxMathFunction(
    {
      id: "ceiling_math",
      canonicalName: "CEILING.MATH",
      category: "math",
      parameters: [
        { kind: "approx-number" },
        { kind: "approx-number", optional: true, defaultValue: 1 },
        { kind: "approx-number", optional: true, defaultValue: 0 },
      ],
    },
    (approxValue, approxSignificance, approxMode, ctx) => (
      toFiniteResult(ceilingMath(approxValue, approxSignificance, approxMode), ctx)
    ),
  ),
  defineBinaryApproxMathFunction(
    {
      id: "ceiling_precise",
      canonicalName: "CEILING.PRECISE",
      category: "math",
      parameters: [
        { kind: "approx-number" },
        { kind: "approx-number", optional: true, defaultValue: 1 },
      ],
    },
    (approxValue, approxSignificance, ctx) => (
      toFiniteResult(preciseCeiling(approxValue, approxSignificance), ctx)
    ),
  ),
  defineBinaryApproxMathFunction(
    {
      id: "iso_ceiling",
      canonicalName: "ISO.CEILING",
      category: "math",
      parameters: [
        { kind: "approx-number" },
        { kind: "approx-number", optional: true, defaultValue: 1 },
      ],
    },
    (approxValue, approxSignificance, ctx) => (
      toFiniteResult(preciseCeiling(approxValue, approxSignificance), ctx)
    ),
  ),
  defineBinaryApproxMathFunction(
    {
      id: "floor",
      canonicalName: "FLOOR",
      category: "math",
    },
    (approxValue, approxSignificance, ctx) => {
      if (isZeroish(approxValue) || isZeroish(approxSignificance)) return ctx.numeric.fromNumber(0);
      if (approxValue > 0 && approxSignificance < 0) return new SpreadsheetError(ErrorType.NUM);
      return toFiniteResult(roundToMultiple(approxValue, approxSignificance, Math.floor), ctx);
    },
  ),
  defineTernaryApproxMathFunction(
    {
      id: "floor_math",
      canonicalName: "FLOOR.MATH",
      category: "math",
      parameters: [
        { kind: "approx-number" },
        { kind: "approx-number", optional: true, defaultValue: 1 },
        { kind: "approx-number", optional: true, defaultValue: 0 },
      ],
    },
    (approxValue, approxSignificance, approxMode, ctx) => (
      toFiniteResult(floorMath(approxValue, approxSignificance, approxMode), ctx)
    ),
  ),
  defineBinaryApproxMathFunction(
    {
      id: "floor_precise",
      canonicalName: "FLOOR.PRECISE",
      category: "math",
      parameters: [
        { kind: "approx-number" },
        { kind: "approx-number", optional: true, defaultValue: 1 },
      ],
    },
    (approxValue, approxSignificance, ctx) => (
      toFiniteResult(preciseFloor(approxValue, approxSignificance), ctx)
    ),
  ),
  defineBinaryApproxMathFunction(
    {
      id: "mround",
      canonicalName: "MROUND",
      category: "math",
    },
    (approxValue, approxMultiple, ctx) => {
      if (isZeroish(approxMultiple)) return new SpreadsheetError(ErrorType.NUM);
      if (isZeroish(approxValue)) return ctx.numeric.fromNumber(0);
      if (approxValue * approxMultiple < 0) return new SpreadsheetError(ErrorType.NUM);
      const absMultiple = Math.abs(approxMultiple);
      return toFiniteResult(roundHalfAwayFromZero(approxValue / absMultiple) * absMultiple, ctx);
    },
  ),
  defineUnaryNonNegativeTruncatedMathFunction(
    {
      id: "fact",
      canonicalName: "FACT",
      category: "math",
    },
    (truncated, ctx) => toFiniteResult(factorial(truncated), ctx),
  ),
  defineUnaryNonNegativeTruncatedMathFunction(
    {
      id: "factdouble",
      canonicalName: "FACTDOUBLE",
      category: "math",
    },
    (truncated, ctx) => toFiniteResult(doubleFactorial(truncated), ctx),
  ),
  defineVectorizedMathFunction(
    {
      id: "combin",
      canonicalName: "COMBIN",
      category: "math",
      parameters: [
        { kind: "non-negative-truncated" },
        { kind: "non-negative-truncated" },
      ],
    },
    ([number, chosen], ctx) => {
      const truncatedNumber = number as number;
      const truncatedChosen = chosen as number;
      if (truncatedNumber < truncatedChosen) {
        return new SpreadsheetError(ErrorType.NUM);
      }
      return toFiniteResult(combinations(truncatedNumber, truncatedChosen), ctx);
    },
  ),
  defineVectorizedMathFunction(
    {
      id: "combina",
      canonicalName: "COMBINA",
      category: "math",
      parameters: [
        { kind: "truncated" },
        { kind: "truncated" },
      ],
    },
    ([number, chosen], ctx) => {
      const truncatedNumber = number as number;
      const truncatedChosen = chosen as number;
      if (truncatedNumber < 0 || truncatedChosen < 0 || truncatedNumber < truncatedChosen) {
        return new SpreadsheetError(ErrorType.NUM);
      }
      if (truncatedNumber === 0 && truncatedChosen === 0) {
        return ctx.numeric.fromNumber(1);
      }
      return toFiniteResult(combinations(truncatedNumber + truncatedChosen - 1, truncatedChosen), ctx);
    },
  ),
  defineVectorizedMathFunction(
    {
      id: "permut",
      canonicalName: "PERMUT",
      category: "math",
      parameters: [
        { kind: "truncated" },
        { kind: "truncated" },
      ],
    },
    ([number, chosen], ctx) => {
      const truncatedNumber = number as number;
      const truncatedChosen = chosen as number;
      if (truncatedNumber <= 0 || truncatedChosen < 0 || truncatedNumber < truncatedChosen) {
        return new SpreadsheetError(ErrorType.NUM);
      }
      return toFiniteResult(permutations(truncatedNumber, truncatedChosen), ctx);
    },
  ),
  defineVectorizedMathFunction(
    {
      id: "permutationa",
      canonicalName: "PERMUTATIONA",
      category: "math",
      parameters: [
        { kind: "truncated" },
        { kind: "truncated" },
      ],
    },
    ([number, chosen], ctx) => {
      const truncatedNumber = number as number;
      const truncatedChosen = chosen as number;
      if (truncatedNumber < 0 || truncatedChosen < 0 || (truncatedNumber === 0 && truncatedChosen > 0)) {
        return new SpreadsheetError(ErrorType.NUM);
      }
      return toFiniteResult(Math.pow(truncatedNumber, truncatedChosen), ctx);
    },
  ),
  {
    id: "gcd",
    canonicalName: "GCD",
    category: "math",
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
    impl: (args, ctx, evaluate) => {
      if (args.length !== 4) return new SpreadsheetError(ErrorType.VALUE);
      const x = evaluate(args[0], ctx);
      const initialPower = evaluate(args[1], ctx);
      const step = evaluate(args[2], ctx);
      const coefficients = collectSeriesCoefficients(args[3], ctx, evaluate);
      if (isError(coefficients)) return coefficients;

      return liftTernaryApproxNumbers(x, initialPower, step, ctx, (
        xValue,
        initialPowerValue,
        stepValue,
      ) => {
        let result = 0;
        for (let index = 0; index < coefficients.length; index += 1) {
          result += coefficients[index] * Math.pow(
            xValue,
            initialPowerValue + (stepValue * index),
          );
        }
        return toFiniteResult(result, ctx);
      });
    },
  },
  {
    id: "sumsq",
    canonicalName: "SUMSQ",
    category: "math",
    impl: (args, ctx, evaluate) => {
      if (args.length < 1) return new SpreadsheetError(ErrorType.VALUE);
      const result = sumSquaresFromArgs(args, ctx, evaluate);
      if (isError(result)) return result;
      return toFiniteResult(result, ctx);
    },
  },
  defineBinaryNumericDigitsMathFunction(
    {
      id: "round",
      canonicalName: "ROUND",
      category: "math",
      parameters: [
        { kind: "numeric" },
        { kind: "count", optional: true, defaultValue: 0 },
      ],
    },
    (numeric, digitCount, ctx) => ctx.numeric.round(numeric, digitCount),
    true,
  ),
  defineBinaryApproxDigitsMathFunction(
    {
      id: "rounddown",
      canonicalName: "ROUNDDOWN",
      category: "math",
    },
    (approxValue, digitCount, ctx) => toFiniteResult(roundTowardZero(approxValue, digitCount), ctx),
  ),
  defineBinaryApproxDigitsMathFunction(
    {
      id: "roundup",
      canonicalName: "ROUNDUP",
      category: "math",
    },
    (approxValue, digitCount, ctx) => toFiniteResult(roundAwayFromZero(approxValue, digitCount), ctx),
  ),
  defineUnaryApproxMathFunction(
    {
      id: "ln",
      canonicalName: "LN",
      category: "math",
    },
    (approxValue, ctx) => {
      if (approxValue <= 0) return new SpreadsheetError(ErrorType.NUM);
      return toFiniteResult(Math.log(approxValue), ctx);
    },
  ),
  defineBinaryApproxMathFunction(
    {
      id: "log",
      canonicalName: "LOG",
      category: "math",
      parameters: [
        { kind: "approx-number" },
        { kind: "approx-number", optional: true, defaultValue: 10 },
      ],
    },
    (approxValue, approxBase, ctx) => {
      if (approxValue <= 0 || approxBase <= 0) return new SpreadsheetError(ErrorType.NUM);
      if (approxBase === 1) return new SpreadsheetError(ErrorType.DIV0);
      return toFiniteResult(Math.log(approxValue) / Math.log(approxBase), ctx);
    },
  ),
  defineUnaryApproxMathFunction(
    {
      id: "log10",
      canonicalName: "LOG10",
      category: "math",
    },
    (approxValue, ctx) => {
      if (approxValue <= 0) return new SpreadsheetError(ErrorType.NUM);
      return toFiniteResult(Math.log10(approxValue), ctx);
    },
  ),
  defineUnaryNumericMathFunction(
    {
      id: "int",
      canonicalName: "INT",
      category: "math",
    },
    (numeric, ctx) => ctx.numeric.floor(numeric),
  ),
  defineBinaryNumericMathFunction(
    {
      id: "mod",
      canonicalName: "MOD",
      category: "math",
    },
    (dividendValue, divisorValue, ctx) => {
      if (ctx.numeric.isZero(divisorValue)) return new SpreadsheetError(ErrorType.DIV0);
      return ctx.numeric.mod(dividendValue, divisorValue);
    },
    true,
  ),
  defineVectorizedMathFunction(
    {
      id: "pi",
      canonicalName: "PI",
      category: "math",
    },
    (_args, ctx) => ctx.numeric.fromNumber(Math.PI),
  ),
  defineVectorizedMathFunction(
    {
      id: "rand",
      canonicalName: "RAND",
      category: "math",
      volatile: true,
    },
    (_args, ctx) => ctx.numeric.fromNumber((ctx.random ?? Math.random)()),
  ),
  defineBinaryApproxMathFunction(
    {
      id: "randbetween",
      canonicalName: "RANDBETWEEN",
      category: "math",
      volatile: true,
    },
    (approxLow, approxHigh, ctx) => {
      const min = Math.ceil(normalizeNearInteger(approxLow));
      const max = Math.floor(normalizeNearInteger(approxHigh));
      if (!Number.isFinite(min) || !Number.isFinite(max)) {
        return new SpreadsheetError(ErrorType.NUM);
      }
      if (Math.abs(min) > MAX_RANDOM_INTEGER || Math.abs(max) > MAX_RANDOM_INTEGER || min > max) {
        return new SpreadsheetError(ErrorType.NUM);
      }

      const span = max - min + 1;
      return ctx.numeric.fromNumber(min + Math.floor((ctx.random ?? Math.random)() * span));
    },
  ),
  defineBinaryApproxMathFunction(
    {
      id: "power",
      canonicalName: "POWER",
      category: "math",
    },
    (baseValue, exponentValue, ctx) => toFiniteResult(Math.pow(baseValue, exponentValue), ctx),
  ),
  defineUnaryApproxMathFunction(
    {
      id: "radians",
      canonicalName: "RADIANS",
      category: "math",
    },
    (approxAngle, ctx) => toFiniteResult((approxAngle * Math.PI) / 180, ctx),
  ),
  defineUnaryApproxMathFunction(
    {
      id: "sec",
      canonicalName: "SEC",
      category: "math",
    },
    (approxAngle, ctx) => {
      if (Math.abs(approxAngle) >= RECIPROCAL_TRIG_MAX_ABS) return new SpreadsheetError(ErrorType.NUM);
      if (isNearOddHalfMultipleOfPi(approxAngle)) return new SpreadsheetError(ErrorType.DIV0);
      return toFiniteResult(1 / Math.cos(approxAngle), ctx);
    },
  ),
  defineUnaryApproxMathFunction(
    {
      id: "sech",
      canonicalName: "SECH",
      category: "math",
    },
    (approxValue, ctx) => {
      if (Math.abs(approxValue) >= RECIPROCAL_TRIG_MAX_ABS) return new SpreadsheetError(ErrorType.NUM);
      return toFiniteResult(1 / Math.cosh(approxValue), ctx);
    },
  ),
  defineUnaryApproxMathFunction(
    {
      id: "sin",
      canonicalName: "SIN",
      category: "math",
    },
    (approxAngle, ctx) => toFiniteResult(Math.sin(approxAngle), ctx),
  ),
  defineUnaryApproxMathFunction(
    {
      id: "sinh",
      canonicalName: "SINH",
      category: "math",
    },
    (approxValue, ctx) => toFiniteResult(Math.sinh(approxValue), ctx),
  ),
  defineUnaryNumericMathFunction(
    {
      id: "sign",
      canonicalName: "SIGN",
      category: "math",
    },
    (numeric, ctx) => {
      const comparison = ctx.numeric.compare(numeric, ctx.numeric.fromNumber(0));
      return ctx.numeric.fromNumber(comparison);
    },
  ),
  defineUnaryApproxMathFunction(
    {
      id: "sqrt",
      canonicalName: "SQRT",
      category: "math",
    },
    (approxValue, ctx) => {
      if (approxValue < 0) return new SpreadsheetError(ErrorType.NUM);
      return toFiniteResult(Math.sqrt(approxValue), ctx);
    },
    true,
  ),
  defineUnaryApproxMathFunction(
    {
      id: "sqrtpi",
      canonicalName: "SQRTPI",
      category: "math",
    },
    (approxValue, ctx) => {
      if (approxValue < 0) return new SpreadsheetError(ErrorType.NUM);
      return toFiniteResult(Math.sqrt(approxValue * Math.PI), ctx);
    },
  ),
  defineUnaryApproxMathFunction(
    {
      id: "tan",
      canonicalName: "TAN",
      category: "math",
    },
    (approxAngle, ctx) => toFiniteResult(Math.tan(approxAngle), ctx),
  ),
  defineUnaryApproxMathFunction(
    {
      id: "tanh",
      canonicalName: "TANH",
      category: "math",
    },
    (approxValue, ctx) => toFiniteResult(Math.tanh(approxValue), ctx),
  ),
  defineBinaryApproxDigitsMathFunction(
    {
      id: "trunc",
      canonicalName: "TRUNC",
      category: "math",
      parameters: [
        { kind: "approx-number" },
        { kind: "count", optional: true, defaultValue: 0 },
      ],
    },
    (approxValue, digitCount, ctx) => toFiniteResult(roundTowardZero(approxValue, digitCount), ctx),
  ),
  defineBinaryApproxMathFunction(
    {
      id: "quotient",
      canonicalName: "QUOTIENT",
      category: "math",
    },
    (approxNumerator, approxDenominator, ctx) => {
      if (approxDenominator === 0) return new SpreadsheetError(ErrorType.DIV0);
      return toFiniteResult(Math.trunc(normalizeNearInteger(approxNumerator / approxDenominator)), ctx);
    },
  ),
  defineUnaryApproxMathFunction(
    {
      id: "odd",
      canonicalName: "ODD",
      category: "math",
    },
    (approxValue, ctx) => toFiniteResult(roundAwayToParity(approxValue, 1), ctx),
  ),
  // ── Bitwise functions ──────────────────────────────────────────────────────
  defineBinaryApproxMathFunction(
    {
      id: "bitand",
      canonicalName: "BITAND",
      category: "math",
    },
    (leftValue, rightValue, ctx) => bitwiseOp(leftValue, rightValue, (a, b) => a & b, ctx),
  ),
  defineBinaryApproxMathFunction(
    {
      id: "bitor",
      canonicalName: "BITOR",
      category: "math",
    },
    (leftValue, rightValue, ctx) => bitwiseOp(leftValue, rightValue, (a, b) => a | b, ctx),
  ),
  defineBinaryApproxMathFunction(
    {
      id: "bitxor",
      canonicalName: "BITXOR",
      category: "math",
    },
    (leftValue, rightValue, ctx) => bitwiseOp(leftValue, rightValue, (a, b) => a ^ b, ctx),
  ),
  defineBinaryApproxMathFunction(
    {
      id: "bitlshift",
      canonicalName: "BITLSHIFT",
      category: "math",
    },
    (numberValue, shiftAmountValue, ctx) => bitwiseShift(numberValue, shiftAmountValue, "left", ctx),
  ),
  defineBinaryApproxMathFunction(
    {
      id: "bitrshift",
      canonicalName: "BITRSHIFT",
      category: "math",
    },
    (numberValue, shiftAmountValue, ctx) => bitwiseShift(numberValue, shiftAmountValue, "right", ctx),
  ),
  // ── Step / comparison functions ────────────────────────────────────────────
  defineBinaryApproxMathFunction(
    {
      id: "delta",
      canonicalName: "DELTA",
      category: "math",
      parameters: [
        { kind: "approx-number" },
        { kind: "approx-number", optional: true, defaultValue: 0 },
      ],
    },
    (number1Value, number2Value, ctx) => ctx.numeric.fromNumber(number1Value === number2Value ? 1 : 0),
  ),
  defineBinaryApproxMathFunction(
    {
      id: "gestep",
      canonicalName: "GESTEP",
      category: "math",
      parameters: [
        { kind: "approx-number" },
        { kind: "approx-number", optional: true, defaultValue: 0 },
      ],
    },
    (numberValue, stepValue, ctx) => ctx.numeric.fromNumber(numberValue >= stepValue ? 1 : 0),
  ),
];
