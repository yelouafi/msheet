import type { ASTNode } from "../ast";
import type { CellValue } from "../../core/types";
import type {
  FormulaFunctionDefinition,
  FormulaFunctionParameter,
} from "../function-definition";
import { SpreadsheetError, ErrorType, isError } from "../../core/errors";
import type { EvalContext } from "../evaluator";
import {
  type CollectedVectorizedFormulaFunctionState,
  defineCollectedVectorizedFormulaFunction,
  defineVectorizedFormulaFunction,
  type VectorizedFormulaFunctionArgument,
} from "../function-runner";
import { coerceScalarToNumeric, coerceToNumeric } from "../coercion";
import { collectNumbers } from "./shared";
import {
  createArrayValue,
  isArrayLikeValue,
  type FormulaResult,
} from "../reference-value";
import type { NumericValue } from "../../numeric";

// ---------------------------------------------------------------------------
// A-variant coercion helper
// In ranges: text → 0, booleans → 1/0, included in count
// Inline scalar args: booleans coerce normally; text strings error #VALUE!
// ---------------------------------------------------------------------------
function collectNumbersA(
  args: ASTNode[],
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): NumericValue[] | SpreadsheetError {
  const numbers: NumericValue[] = [];
  for (const arg of args) {
    const values =
      arg.type === "range"
        ? ctx.getRangeValues(
            arg.start.sheet ?? ctx.currentSheet,
            Math.min(arg.start.row, arg.end.row),
            Math.min(arg.start.col, arg.end.col),
            Math.max(arg.start.row, arg.end.row),
            Math.max(arg.start.col, arg.end.col),
          )
        : null;

    if (values) {
      // Range: text → 0, booleans → 1/0, null/"" → skip
      for (const row of values) {
        for (const value of row) {
          if (isError(value)) return value;
          if (value === null || value === "") continue;
          // Text in a range → 0
          if (typeof value === "string") {
            numbers.push(ctx.numeric.fromNumber(0));
            continue;
          }
          // Boolean in a range → 1/0
          if (typeof value === "boolean") {
            numbers.push(ctx.numeric.fromNumber(value ? 1 : 0));
            continue;
          }
          const numeric = coerceScalarToNumeric(value, ctx.numeric);
          if (isError(numeric)) return numeric;
          numbers.push(numeric);
        }
      }
      continue;
    }

    // Non-range arg: evaluate, then coerce (booleans ok, non-numeric text → #VALUE!)
    const value = evaluate(arg, ctx);
    if (isError(value)) return value;

    if (isArrayLikeValue(value)) {
      // Treat array-like same as range
      for (const row of value.values) {
        for (const cell of row) {
          if (isError(cell)) return cell;
          if (cell === null || cell === "") continue;
          if (typeof cell === "string") {
            numbers.push(ctx.numeric.fromNumber(0));
            continue;
          }
          if (typeof cell === "boolean") {
            numbers.push(ctx.numeric.fromNumber(cell ? 1 : 0));
            continue;
          }
          const numeric = coerceScalarToNumeric(cell, ctx.numeric);
          if (isError(numeric)) return numeric;
          numbers.push(numeric);
        }
      }
      continue;
    }

    if (value === null || value === "") continue;
    // Scalar: coerce normally (booleans → 1/0, text strings → #VALUE!)
    const numeric = coerceToNumeric(value, ctx.numeric);
    if (isError(numeric)) return numeric;
    numbers.push(numeric);
  }
  return numbers;
}

// ---------------------------------------------------------------------------
// Utility: convert NumericValue[] to plain JS numbers
// ---------------------------------------------------------------------------
function toFloats(numbers: NumericValue[], ctx: EvalContext): number[] {
  return numbers.map((n) => ctx.numeric.toApproxNumber(n));
}

type StatisticsDescriptiveEvalContext = Parameters<FormulaFunctionDefinition["impl"]>[1];
type StatisticsDescriptiveFunctionBase = Omit<FormulaFunctionDefinition, "impl" | "parameters">;

function defineVectorizedDescriptiveFunction(
  definition: StatisticsDescriptiveFunctionBase & {
    parameters?: readonly FormulaFunctionParameter[];
    propagateErrors?: boolean;
  },
  implementation: (
    args: readonly VectorizedFormulaFunctionArgument[],
    ctx: StatisticsDescriptiveEvalContext,
  ) => CellValue,
): FormulaFunctionDefinition {
  return defineVectorizedFormulaFunction<StatisticsDescriptiveEvalContext>(
    definition,
    implementation,
  );
}

function defineCollectedDescriptiveFunction<TCollected>(
  definition: StatisticsDescriptiveFunctionBase & {
    parameters: readonly FormulaFunctionParameter[];
    propagateErrors?: boolean;
  },
  collect: (
    args: ASTNode[],
    ctx: StatisticsDescriptiveEvalContext,
    evaluate: (node: ASTNode, ctx: StatisticsDescriptiveEvalContext) => FormulaResult,
  ) => CollectedVectorizedFormulaFunctionState<TCollected> | SpreadsheetError,
  implementation: (
    collected: TCollected,
    args: readonly VectorizedFormulaFunctionArgument[],
    ctx: StatisticsDescriptiveEvalContext,
  ) => CellValue,
): FormulaFunctionDefinition {
  return defineCollectedVectorizedFormulaFunction<TCollected, StatisticsDescriptiveEvalContext>(
    definition,
    collect,
    implementation,
  );
}

// ---------------------------------------------------------------------------
// Sample variance (n-1 denominator)
// ---------------------------------------------------------------------------
function sampleVariance(xs: number[]): number {
  const n = xs.length;
  if (n < 2) return NaN;
  const mean = xs.reduce((a, b) => a + b, 0) / n;
  const ssq = xs.reduce((a, x) => a + (x - mean) ** 2, 0);
  return ssq / (n - 1);
}

// ---------------------------------------------------------------------------
// Population variance (n denominator)
// ---------------------------------------------------------------------------
function populationVariance(xs: number[]): number {
  const n = xs.length;
  if (n < 1) return NaN;
  const mean = xs.reduce((a, b) => a + b, 0) / n;
  const ssq = xs.reduce((a, x) => a + (x - mean) ** 2, 0);
  return ssq / n;
}

// ---------------------------------------------------------------------------
// VARA — sample variance with A-coercion
// ---------------------------------------------------------------------------
const varaFn: FormulaFunctionDefinition = {
  id: "vara",
  canonicalName: "VARA",
  category: "statistics",
  localizedNames: { en: ["VARA"], fr: ["VARA"] },
  impl(args, ctx, evaluate) {
    if (args.length < 1) return new SpreadsheetError(ErrorType.VALUE);
    const nums = collectNumbersA(args, ctx, evaluate);
    if (isError(nums)) return nums;
    if (nums.length < 2) return new SpreadsheetError(ErrorType.DIV0);
    const xs = toFloats(nums, ctx);
    const v = sampleVariance(xs);
    return ctx.numeric.fromNumber(v);
  },
};

// ---------------------------------------------------------------------------
// VARPA — population variance with A-coercion
// ---------------------------------------------------------------------------
const varpaFn: FormulaFunctionDefinition = {
  id: "varpa",
  canonicalName: "VARPA",
  category: "statistics",
  localizedNames: { en: ["VARPA"], fr: ["VARPA"] },
  impl(args, ctx, evaluate) {
    if (args.length < 1) return new SpreadsheetError(ErrorType.VALUE);
    const nums = collectNumbersA(args, ctx, evaluate);
    if (isError(nums)) return nums;
    if (nums.length < 1) return new SpreadsheetError(ErrorType.DIV0);
    const xs = toFloats(nums, ctx);
    const v = populationVariance(xs);
    return ctx.numeric.fromNumber(v);
  },
};

// ---------------------------------------------------------------------------
// STDEVA — sample std dev with A-coercion
// ---------------------------------------------------------------------------
const stdevaFn: FormulaFunctionDefinition = {
  id: "stdeva",
  canonicalName: "STDEVA",
  category: "statistics",
  localizedNames: { en: ["STDEVA"], fr: ["STDEVA"] },
  impl(args, ctx, evaluate) {
    if (args.length < 1) return new SpreadsheetError(ErrorType.VALUE);
    const nums = collectNumbersA(args, ctx, evaluate);
    if (isError(nums)) return nums;
    if (nums.length < 2) return new SpreadsheetError(ErrorType.DIV0);
    const xs = toFloats(nums, ctx);
    const v = sampleVariance(xs);
    return ctx.numeric.fromNumber(Math.sqrt(v));
  },
};

// ---------------------------------------------------------------------------
// STDEVPA — population std dev with A-coercion
// ---------------------------------------------------------------------------
const stdevpaFn: FormulaFunctionDefinition = {
  id: "stdevpa",
  canonicalName: "STDEVPA",
  category: "statistics",
  localizedNames: { en: ["STDEVPA"], fr: ["STDEVPA"] },
  impl(args, ctx, evaluate) {
    if (args.length < 1) return new SpreadsheetError(ErrorType.VALUE);
    const nums = collectNumbersA(args, ctx, evaluate);
    if (isError(nums)) return nums;
    if (nums.length < 1) return new SpreadsheetError(ErrorType.DIV0);
    const xs = toFloats(nums, ctx);
    const v = populationVariance(xs);
    return ctx.numeric.fromNumber(Math.sqrt(v));
  },
};

// ---------------------------------------------------------------------------
// AVEDEV — mean absolute deviation
// ---------------------------------------------------------------------------
const avedevFn: FormulaFunctionDefinition = {
  id: "avedev",
  canonicalName: "AVEDEV",
  category: "statistics",
  localizedNames: { en: ["AVEDEV"], fr: ["AVEDEV"] },
  impl(args, ctx, evaluate) {
    if (args.length < 1) return new SpreadsheetError(ErrorType.VALUE);
    const nums = collectNumbers(args, ctx, evaluate);
    if (isError(nums)) return nums;
    if (nums.length < 1) return new SpreadsheetError(ErrorType.DIV0);
    const xs = toFloats(nums, ctx);
    const n = xs.length;
    const mean = xs.reduce((a, b) => a + b, 0) / n;
    const mad = xs.reduce((a, x) => a + Math.abs(x - mean), 0) / n;
    return ctx.numeric.fromNumber(mad);
  },
};

// ---------------------------------------------------------------------------
// DEVSQ — sum of squared deviations from mean
// ---------------------------------------------------------------------------
const devsqFn: FormulaFunctionDefinition = {
  id: "devsq",
  canonicalName: "DEVSQ",
  category: "statistics",
  localizedNames: { en: ["DEVSQ"], fr: ["DEVSQ"] },
  impl(args, ctx, evaluate) {
    if (args.length < 1) return new SpreadsheetError(ErrorType.VALUE);
    const nums = collectNumbers(args, ctx, evaluate);
    if (isError(nums)) return nums;
    if (nums.length < 1) return new SpreadsheetError(ErrorType.DIV0);
    const xs = toFloats(nums, ctx);
    const n = xs.length;
    const mean = xs.reduce((a, b) => a + b, 0) / n;
    const ssq = xs.reduce((a, x) => a + (x - mean) ** 2, 0);
    return ctx.numeric.fromNumber(ssq);
  },
};

// ---------------------------------------------------------------------------
// GEOMEAN — geometric mean
// ---------------------------------------------------------------------------
const geomeanFn: FormulaFunctionDefinition = {
  id: "geomean",
  canonicalName: "GEOMEAN",
  category: "statistics",
  localizedNames: { en: ["GEOMEAN"], fr: ["GEOMEAN"] },
  impl(args, ctx, evaluate) {
    if (args.length < 1) return new SpreadsheetError(ErrorType.VALUE);
    const nums = collectNumbers(args, ctx, evaluate);
    if (isError(nums)) return nums;
    if (nums.length < 1) return new SpreadsheetError(ErrorType.NUM);
    const xs = toFloats(nums, ctx);
    for (const x of xs) {
      if (x <= 0) return new SpreadsheetError(ErrorType.NUM);
    }
    const n = xs.length;
    // Use product then nth-root for small n; log-sum for large n to avoid overflow
    if (n <= 20) {
      const product = xs.reduce((a, x) => a * x, 1);
      return ctx.numeric.fromNumber(Math.pow(product, 1 / n));
    }
    const logSum = xs.reduce((a, x) => a + Math.log(x), 0);
    return ctx.numeric.fromNumber(Math.exp(logSum / n));
  },
};

// ---------------------------------------------------------------------------
// HARMEAN — harmonic mean
// ---------------------------------------------------------------------------
const harmeanFn: FormulaFunctionDefinition = {
  id: "harmean",
  canonicalName: "HARMEAN",
  category: "statistics",
  localizedNames: { en: ["HARMEAN"], fr: ["HARMEAN"] },
  impl(args, ctx, evaluate) {
    if (args.length < 1) return new SpreadsheetError(ErrorType.VALUE);
    const nums = collectNumbers(args, ctx, evaluate);
    if (isError(nums)) return nums;
    if (nums.length < 1) return new SpreadsheetError(ErrorType.NUM);
    const xs = toFloats(nums, ctx);
    for (const x of xs) {
      if (x <= 0) return new SpreadsheetError(ErrorType.NUM);
    }
    const n = xs.length;
    const reciprocalSum = xs.reduce((a, x) => a + 1 / x, 0);
    return ctx.numeric.fromNumber(n / reciprocalSum);
  },
};

// ---------------------------------------------------------------------------
// STANDARDIZE — z-score: (x - mean) / std_dev
// ---------------------------------------------------------------------------
const standardizeFn = defineVectorizedDescriptiveFunction(
  {
    id: "standardize",
    canonicalName: "STANDARDIZE",
    category: "statistics",
    localizedNames: { en: ["STANDARDIZE"], fr: ["STANDARDIZE"] },
    parameters: [
      { kind: "approx-number" },
      { kind: "approx-number" },
      { kind: "approx-number" },
    ],
  },
  ([x, mean, sd], ctx) => {
    if ((sd as number) <= 0) return new SpreadsheetError(ErrorType.NUM);
    return ctx.numeric.fromNumber(((x as number) - (mean as number)) / (sd as number));
  },
);

// ---------------------------------------------------------------------------
// SKEW — sample skewness
// n/(n-1)/(n-2) * Σ((xi-mean)/s)^3   requires n >= 3
// ---------------------------------------------------------------------------
const skewFn: FormulaFunctionDefinition = {
  id: "skew",
  canonicalName: "SKEW",
  category: "statistics",
  localizedNames: { en: ["SKEW"], fr: ["SKEW"] },
  impl(args, ctx, evaluate) {
    if (args.length < 1) return new SpreadsheetError(ErrorType.VALUE);
    const nums = collectNumbers(args, ctx, evaluate);
    if (isError(nums)) return nums;
    const xs = toFloats(nums, ctx);
    const n = xs.length;
    if (n < 3) return new SpreadsheetError(ErrorType.DIV0);
    const mean = xs.reduce((a, b) => a + b, 0) / n;
    const s = Math.sqrt(sampleVariance(xs));
    if (s === 0) return new SpreadsheetError(ErrorType.DIV0);
    const cubedSum = xs.reduce((a, x) => a + ((x - mean) / s) ** 3, 0);
    const result = (n / ((n - 1) * (n - 2))) * cubedSum;
    return ctx.numeric.fromNumber(result);
  },
};

// ---------------------------------------------------------------------------
// SKEW.P — population skewness
// (1/n) * Σ((xi-mean)/sigma_pop)^3   requires n >= 1
// ---------------------------------------------------------------------------
const skewPFn: FormulaFunctionDefinition = {
  id: "skew.p",
  canonicalName: "SKEW.P",
  category: "statistics",
  localizedNames: { en: ["SKEW.P"], fr: ["SKEW.P"] },
  impl(args, ctx, evaluate) {
    if (args.length < 1) return new SpreadsheetError(ErrorType.VALUE);
    const nums = collectNumbers(args, ctx, evaluate);
    if (isError(nums)) return nums;
    const xs = toFloats(nums, ctx);
    const n = xs.length;
    if (n < 1) return new SpreadsheetError(ErrorType.DIV0);
    const mean = xs.reduce((a, b) => a + b, 0) / n;
    const sigma = Math.sqrt(populationVariance(xs));
    if (sigma === 0) return new SpreadsheetError(ErrorType.DIV0);
    const cubedSum = xs.reduce((a, x) => a + ((x - mean) / sigma) ** 3, 0);
    const result = cubedSum / n;
    return ctx.numeric.fromNumber(result);
  },
};

// ---------------------------------------------------------------------------
// KURT — excess kurtosis (Fisher's definition)
// n(n+1)/((n-1)(n-2)(n-3)) * Σ((xi-mean)/s)^4 - 3(n-1)^2/((n-2)(n-3))
// Requires n >= 4
// ---------------------------------------------------------------------------
const kurtFn: FormulaFunctionDefinition = {
  id: "kurt",
  canonicalName: "KURT",
  category: "statistics",
  localizedNames: { en: ["KURT"], fr: ["KURT"] },
  impl(args, ctx, evaluate) {
    if (args.length < 1) return new SpreadsheetError(ErrorType.VALUE);
    const nums = collectNumbers(args, ctx, evaluate);
    if (isError(nums)) return nums;
    const xs = toFloats(nums, ctx);
    const n = xs.length;
    if (n < 4) return new SpreadsheetError(ErrorType.DIV0);
    const mean = xs.reduce((a, b) => a + b, 0) / n;
    const s = Math.sqrt(sampleVariance(xs));
    if (s === 0) return new SpreadsheetError(ErrorType.DIV0);
    const fourthSum = xs.reduce((a, x) => a + ((x - mean) / s) ** 4, 0);
    const result =
      ((n * (n + 1)) / ((n - 1) * (n - 2) * (n - 3))) * fourthSum -
      (3 * (n - 1) ** 2) / ((n - 2) * (n - 3));
    return ctx.numeric.fromNumber(result);
  },
};

// ---------------------------------------------------------------------------
// TRIMMEAN — trimmed mean
// Trim floor(n * percent / 2) values from each tail, then average remainder
// ---------------------------------------------------------------------------
const trimmeanFn = defineCollectedDescriptiveFunction<number[]>(
  {
    id: "trimmean",
    canonicalName: "TRIMMEAN",
    category: "statistics",
    localizedNames: { en: ["TRIMMEAN"], fr: ["TRIMMEAN"] },
    parameters: [{ kind: "approx-number" }],
  },
  (args, ctx, evaluate) => {
    if (args.length < 2) return new SpreadsheetError(ErrorType.VALUE);

    const nums = collectNumbers([args[0]], ctx, evaluate);
    if (isError(nums)) return nums;
    if (nums.length < 1) return new SpreadsheetError(ErrorType.NUM);

    const xs = toFloats(nums, ctx);
    xs.sort((a, b) => a - b);
    return { collected: xs, liftedArgs: [args[1]] };
  },
  (xs, [percent], ctx) => {
    const approxPercent = percent as number;
    if (approxPercent < 0 || approxPercent >= 1) {
      return new SpreadsheetError(ErrorType.NUM);
    }

    const trimCount = Math.floor(xs.length * approxPercent / 2);
    const trimmed = xs.slice(trimCount, xs.length - trimCount);
    const mean = trimmed.reduce((a, b) => a + b, 0) / trimmed.length;
    return ctx.numeric.fromNumber(mean);
  },
);

// ---------------------------------------------------------------------------
// MODE.MULT — array-native: vertical spill of every value tied for the
// highest frequency, in first-seen order. #N/A when no duplicates exist.
// ---------------------------------------------------------------------------
const modeMultFn: FormulaFunctionDefinition = {
  id: "mode.mult",
  canonicalName: "MODE.MULT",
  category: "statistics",
  localizedNames: { en: ["MODE.MULT"], fr: ["MODE.MULTIPLE", "MODE.MULT"] },
  impl(args, ctx, evaluate) {
    if (args.length < 1) return new SpreadsheetError(ErrorType.VALUE);
    const nums = collectNumbers(args, ctx, evaluate);
    if (isError(nums)) return nums;
    if (nums.length === 0) return new SpreadsheetError(ErrorType.NA);

    const xs = toFloats(nums, ctx);

    // Preserve first-seen order for tie resolution.
    const freq = new Map<number, number>();
    const order: number[] = [];
    for (const x of xs) {
      if (!freq.has(x)) {
        order.push(x);
        freq.set(x, 0);
      }
      freq.set(x, (freq.get(x) as number) + 1);
    }

    let maxFreq = 0;
    for (const v of order) {
      const f = freq.get(v) as number;
      if (f > maxFreq) maxFreq = f;
    }

    if (maxFreq < 2) return new SpreadsheetError(ErrorType.NA);

    const modes = order.filter((v) => freq.get(v) === maxFreq);
    const values: CellValue[][] = modes.map((m) => [ctx.numeric.fromNumber(m)]);
    return createArrayValue({
      height: modes.length,
      width: 1,
      values,
    });
  },
};

// ---------------------------------------------------------------------------
// Export
// ---------------------------------------------------------------------------
export const STATISTICS_DESCRIPTIVE_FUNCTIONS: FormulaFunctionDefinition[] = [
  varaFn,
  varpaFn,
  stdevaFn,
  stdevpaFn,
  avedevFn,
  devsqFn,
  geomeanFn,
  harmeanFn,
  standardizeFn,
  skewFn,
  skewPFn,
  kurtFn,
  trimmeanFn,
  modeMultFn,
];
