import type { ASTNode } from "../ast";
import type { FormulaFunctionDefinition } from "../function-definition";
import { SpreadsheetError, ErrorType, isError } from "../../core/errors";
import { coerceScalarToNumeric } from "../coercion";
import type { EvalContext } from "../evaluator";
import { collectNumbers } from "./shared";
import { isArrayLikeValue, type FormulaResult } from "../reference-value";
import type { CellValue } from "../../core/types";
import { defineVectorizedFormulaFunction } from "../function-runner";

// ---------------------------------------------------------------------------
// Helper: flatten a 2D CellValue array to a 1D number array, skipping blanks
// and text. Returns SpreadsheetError on first error cell.
// ---------------------------------------------------------------------------
function flattenToNumbers(
  grid: CellValue[][],
  ctx: EvalContext,
): number[] | SpreadsheetError {
  const nums: number[] = [];
  for (const row of grid) {
    for (const cell of row) {
      if (isError(cell)) return cell;
      if (cell === null || cell === "") continue;
      if (typeof cell === "string") continue; // silently skip text
      const numeric = coerceScalarToNumeric(cell, ctx.numeric);
      if (isError(numeric)) return numeric;
      nums.push(ctx.numeric.toApproxNumber(numeric));
    }
  }
  return nums;
}

// ---------------------------------------------------------------------------
// Helper: collect two parallel number arrays from two AST args.
// Returns #N/A if lengths differ.
// ---------------------------------------------------------------------------
function collectPairedNumbers(
  arg1: ASTNode,
  arg2: ASTNode,
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): [number[], number[]] | SpreadsheetError {
  const v1 = evaluate(arg1, ctx);
  const v2 = evaluate(arg2, ctx);
  if (isError(v1)) return v1;
  if (isError(v2)) return v2;

  let nums1: number[] | SpreadsheetError;
  let nums2: number[] | SpreadsheetError;

  if (isArrayLikeValue(v1)) {
    nums1 = flattenToNumbers(v1.values, ctx);
  } else {
    // scalar
    if (v1 === null || v1 === "") {
      nums1 = [];
    } else {
      const n = coerceScalarToNumeric(v1, ctx.numeric);
      if (isError(n)) return n;
      nums1 = [ctx.numeric.toApproxNumber(n)];
    }
  }
  if (isError(nums1)) return nums1;

  if (isArrayLikeValue(v2)) {
    nums2 = flattenToNumbers(v2.values, ctx);
  } else {
    if (v2 === null || v2 === "") {
      nums2 = [];
    } else {
      const n = coerceScalarToNumeric(v2, ctx.numeric);
      if (isError(n)) return n;
      nums2 = [ctx.numeric.toApproxNumber(n)];
    }
  }
  if (isError(nums2)) return nums2;

  if (nums1.length !== nums2.length) {
    return new SpreadsheetError(ErrorType.NA);
  }

  return [nums1, nums2];
}

// ---------------------------------------------------------------------------
// Variance helpers
// ---------------------------------------------------------------------------
function sampleVariance(nums: number[]): number {
  const n = nums.length;
  const mean = nums.reduce((s, x) => s + x, 0) / n;
  const ss = nums.reduce((s, x) => s + (x - mean) ** 2, 0);
  return ss / (n - 1);
}

function populationVariance(nums: number[]): number {
  const n = nums.length;
  const mean = nums.reduce((s, x) => s + x, 0) / n;
  const ss = nums.reduce((s, x) => s + (x - mean) ** 2, 0);
  return ss / n;
}

// ---------------------------------------------------------------------------
// Covariance helpers
// ---------------------------------------------------------------------------
function populationCovariance(xs: number[], ys: number[]): number {
  const n = xs.length;
  const mx = xs.reduce((s, x) => s + x, 0) / n;
  const my = ys.reduce((s, y) => s + y, 0) / n;
  return xs.reduce((s, x, i) => s + (x - mx) * (ys[i] - my), 0) / n;
}

function sampleCovariance(xs: number[], ys: number[]): number {
  const n = xs.length;
  const mx = xs.reduce((s, x) => s + x, 0) / n;
  const my = ys.reduce((s, y) => s + y, 0) / n;
  return xs.reduce((s, x, i) => s + (x - mx) * (ys[i] - my), 0) / (n - 1);
}

// ---------------------------------------------------------------------------
// Pearson r
// ---------------------------------------------------------------------------
function pearsonR(xs: number[], ys: number[]): number | SpreadsheetError {
  const n = xs.length;
  const mx = xs.reduce((s, x) => s + x, 0) / n;
  const my = ys.reduce((s, y) => s + y, 0) / n;
  let cov = 0, varX = 0, varY = 0;
  for (let i = 0; i < n; i++) {
    const dx = xs[i] - mx;
    const dy = ys[i] - my;
    cov += dx * dy;
    varX += dx * dx;
    varY += dy * dy;
  }
  const denom = Math.sqrt(varX * varY);
  if (denom === 0) return new SpreadsheetError(ErrorType.DIV0);
  return cov / denom;
}

// ---------------------------------------------------------------------------
// Slope / intercept helpers
// ---------------------------------------------------------------------------
function regressionSlope(ys: number[], xs: number[]): number | SpreadsheetError {
  const n = xs.length;
  const mx = xs.reduce((s, x) => s + x, 0) / n;
  const my = ys.reduce((s, y) => s + y, 0) / n;
  let num = 0, den = 0;
  for (let i = 0; i < n; i++) {
    num += (xs[i] - mx) * (ys[i] - my);
    den += (xs[i] - mx) ** 2;
  }
  if (den === 0) return new SpreadsheetError(ErrorType.DIV0);
  return num / den;
}

// ---------------------------------------------------------------------------
// FUNCTION DEFINITIONS
// ---------------------------------------------------------------------------

export const STATISTICS_REGRESSION_FUNCTIONS: FormulaFunctionDefinition[] = [
  // -----------------------------------------------------------------------
  // VAR.S  (sample variance, n-1 divisor)
  // -----------------------------------------------------------------------
  {
    id: "var_s",
    canonicalName: "VAR.S",
    aliases: ["VAR"],
    category: "statistics",
    localizedNames: {
      en: ["VAR.S", "VAR"],
      fr: ["VAR.S", "VAR"],
    },
    impl(args, ctx, evaluate) {
      const nums = collectNumbers(args, ctx, evaluate);
      if (isError(nums)) return nums;
      if (nums.length < 2) return new SpreadsheetError(ErrorType.DIV0);
      const ns = nums.map((n) => ctx.numeric.toApproxNumber(n));
      return ctx.numeric.fromNumber(sampleVariance(ns));
    },
  },

  // -----------------------------------------------------------------------
  // VAR.P  (population variance, n divisor)
  // -----------------------------------------------------------------------
  {
    id: "var_p",
    canonicalName: "VAR.P",
    aliases: ["VARP"],
    category: "statistics",
    localizedNames: {
      en: ["VAR.P", "VARP"],
      fr: ["VAR.P", "VARP"],
    },
    impl(args, ctx, evaluate) {
      const nums = collectNumbers(args, ctx, evaluate);
      if (isError(nums)) return nums;
      if (nums.length < 1) return new SpreadsheetError(ErrorType.DIV0);
      const ns = nums.map((n) => ctx.numeric.toApproxNumber(n));
      return ctx.numeric.fromNumber(populationVariance(ns));
    },
  },

  // -----------------------------------------------------------------------
  // STDEV.S  (sample standard deviation)
  // -----------------------------------------------------------------------
  {
    id: "stdev_s",
    canonicalName: "STDEV.S",
    aliases: ["STDEV"],
    category: "statistics",
    localizedNames: {
      en: ["STDEV.S", "STDEV"],
      fr: ["STDEV.S", "STDEV"],
    },
    impl(args, ctx, evaluate) {
      const nums = collectNumbers(args, ctx, evaluate);
      if (isError(nums)) return nums;
      if (nums.length < 2) return new SpreadsheetError(ErrorType.DIV0);
      const ns = nums.map((n) => ctx.numeric.toApproxNumber(n));
      return ctx.numeric.fromNumber(Math.sqrt(sampleVariance(ns)));
    },
  },

  // -----------------------------------------------------------------------
  // STDEV.P  (population standard deviation)
  // -----------------------------------------------------------------------
  {
    id: "stdev_p",
    canonicalName: "STDEV.P",
    aliases: ["STDEVP"],
    category: "statistics",
    localizedNames: {
      en: ["STDEV.P", "STDEVP"],
      fr: ["STDEV.P", "STDEVP"],
    },
    impl(args, ctx, evaluate) {
      const nums = collectNumbers(args, ctx, evaluate);
      if (isError(nums)) return nums;
      if (nums.length < 1) return new SpreadsheetError(ErrorType.DIV0);
      const ns = nums.map((n) => ctx.numeric.toApproxNumber(n));
      return ctx.numeric.fromNumber(Math.sqrt(populationVariance(ns)));
    },
  },

  // -----------------------------------------------------------------------
  // COVARIANCE.P  (population covariance)
  // -----------------------------------------------------------------------
  {
    id: "covariance_p",
    canonicalName: "COVARIANCE.P",
    aliases: ["COVAR"],
    category: "statistics",
    localizedNames: {
      en: ["COVARIANCE.P", "COVAR"],
      fr: ["COVARIANCE.P", "COVAR"],
    },
    impl(args, ctx, evaluate) {
      const paired = collectPairedNumbers(args[0], args[1], ctx, evaluate);
      if (isError(paired)) return paired;
      const [xs, ys] = paired;
      if (xs.length < 1) return new SpreadsheetError(ErrorType.DIV0);
      return ctx.numeric.fromNumber(populationCovariance(xs, ys));
    },
  },

  // -----------------------------------------------------------------------
  // COVARIANCE.S  (sample covariance)
  // -----------------------------------------------------------------------
  {
    id: "covariance_s",
    canonicalName: "COVARIANCE.S",
    category: "statistics",
    localizedNames: {
      en: ["COVARIANCE.S"],
      fr: ["COVARIANCE.S"],
    },
    impl(args, ctx, evaluate) {
      const paired = collectPairedNumbers(args[0], args[1], ctx, evaluate);
      if (isError(paired)) return paired;
      const [xs, ys] = paired;
      if (xs.length < 2) return new SpreadsheetError(ErrorType.DIV0);
      return ctx.numeric.fromNumber(sampleCovariance(xs, ys));
    },
  },

  // -----------------------------------------------------------------------
  // CORREL  (Pearson correlation coefficient)
  // -----------------------------------------------------------------------
  {
    id: "correl",
    canonicalName: "CORREL",
    aliases: ["PEARSON"],
    category: "statistics",
    localizedNames: {
      en: ["CORREL", "PEARSON"],
      fr: ["CORREL", "PEARSON"],
    },
    impl(args, ctx, evaluate) {
      const paired = collectPairedNumbers(args[0], args[1], ctx, evaluate);
      if (isError(paired)) return paired;
      const [xs, ys] = paired;
      if (xs.length < 2) return new SpreadsheetError(ErrorType.DIV0);
      const r = pearsonR(xs, ys);
      if (isError(r)) return r;
      return ctx.numeric.fromNumber(r);
    },
  },

  // -----------------------------------------------------------------------
  // RSQ  (coefficient of determination = r²)
  // -----------------------------------------------------------------------
  {
    id: "rsq",
    canonicalName: "RSQ",
    category: "statistics",
    localizedNames: {
      en: ["RSQ"],
      fr: ["RSQ"],
    },
    impl(args, ctx, evaluate) {
      const paired = collectPairedNumbers(args[0], args[1], ctx, evaluate);
      if (isError(paired)) return paired;
      const [xs, ys] = paired;
      if (xs.length < 2) return new SpreadsheetError(ErrorType.DIV0);
      const r = pearsonR(xs, ys);
      if (isError(r)) return r;
      return ctx.numeric.fromNumber(r * r);
    },
  },

  // -----------------------------------------------------------------------
  // SLOPE  (regression slope; signature: SLOPE(known_y, known_x))
  // -----------------------------------------------------------------------
  {
    id: "slope",
    canonicalName: "SLOPE",
    category: "statistics",
    localizedNames: {
      en: ["SLOPE"],
      fr: ["SLOPE"],
    },
    impl(args, ctx, evaluate) {
      // args[0] = known_y's, args[1] = known_x's
      const paired = collectPairedNumbers(args[0], args[1], ctx, evaluate);
      if (isError(paired)) return paired;
      const [ys, xs] = paired;
      if (xs.length < 2) return new SpreadsheetError(ErrorType.DIV0);
      const s = regressionSlope(ys, xs);
      if (isError(s)) return s;
      return ctx.numeric.fromNumber(s);
    },
  },

  // -----------------------------------------------------------------------
  // INTERCEPT  (regression intercept; signature: INTERCEPT(known_y, known_x))
  // -----------------------------------------------------------------------
  {
    id: "intercept",
    canonicalName: "INTERCEPT",
    category: "statistics",
    localizedNames: {
      en: ["INTERCEPT"],
      fr: ["INTERCEPT"],
    },
    impl(args, ctx, evaluate) {
      // args[0] = known_y's, args[1] = known_x's
      const paired = collectPairedNumbers(args[0], args[1], ctx, evaluate);
      if (isError(paired)) return paired;
      const [ys, xs] = paired;
      if (xs.length < 2) return new SpreadsheetError(ErrorType.DIV0);
      const s = regressionSlope(ys, xs);
      if (isError(s)) return s;
      const n = xs.length;
      const mx = xs.reduce((a, x) => a + x, 0) / n;
      const my = ys.reduce((a, y) => a + y, 0) / n;
      return ctx.numeric.fromNumber(my - s * mx);
    },
  },

  // -----------------------------------------------------------------------
  // STEYX  (standard error of predicted y)
  // -----------------------------------------------------------------------
  {
    id: "steyx",
    canonicalName: "STEYX",
    category: "statistics",
    localizedNames: {
      en: ["STEYX"],
      fr: ["STEYX"],
    },
    impl(args, ctx, evaluate) {
      // args[0] = known_y's, args[1] = known_x's
      const paired = collectPairedNumbers(args[0], args[1], ctx, evaluate);
      if (isError(paired)) return paired;
      const [ys, xs] = paired;
      if (xs.length < 3) return new SpreadsheetError(ErrorType.DIV0);
      const s = regressionSlope(ys, xs);
      if (isError(s)) return s;
      const n = xs.length;
      const mx = xs.reduce((a, x) => a + x, 0) / n;
      const my = ys.reduce((a, y) => a + y, 0) / n;
      const intercept = my - s * mx;
      const sse = ys.reduce((sum, y, i) => {
        const yhat = intercept + s * xs[i];
        return sum + (y - yhat) ** 2;
      }, 0);
      return ctx.numeric.fromNumber(Math.sqrt(sse / (n - 2)));
    },
  },

  // -----------------------------------------------------------------------
  // FISHER  (Fisher transformation)
  // 0.5 * ln((1+x)/(1-x)); domain is open interval (-1, 1).
  // -----------------------------------------------------------------------
  defineVectorizedFormulaFunction(
    {
      id: "fisher",
      canonicalName: "FISHER",
      category: "statistics",
      localizedNames: { en: ["FISHER"], fr: ["FISHER"] },
      parameters: [{ kind: "strict-approx-number" }],
    },
    (args, ctx): CellValue => {
      const x = args[0] as number;
      if (!Number.isFinite(x)) return new SpreadsheetError(ErrorType.NUM);
      if (x <= -1 || x >= 1) return new SpreadsheetError(ErrorType.NUM);
      return ctx.numeric.fromNumber(0.5 * Math.log((1 + x) / (1 - x)));
    },
  ),

  // -----------------------------------------------------------------------
  // FISHERINV  (inverse Fisher)
  // (exp(2y) - 1) / (exp(2y) + 1) = tanh(y). Defined on all finite y.
  // -----------------------------------------------------------------------
  defineVectorizedFormulaFunction(
    {
      id: "fisherinv",
      canonicalName: "FISHERINV",
      category: "statistics",
      localizedNames: { en: ["FISHERINV"], fr: ["FISHERINV"] },
      parameters: [{ kind: "strict-approx-number" }],
    },
    (args, ctx): CellValue => {
      const y = args[0] as number;
      if (!Number.isFinite(y)) return new SpreadsheetError(ErrorType.NUM);
      return ctx.numeric.fromNumber(Math.tanh(y));
    },
  ),
];
