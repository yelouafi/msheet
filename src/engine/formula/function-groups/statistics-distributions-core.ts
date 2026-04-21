import type { CellValue } from "../../core/types";
import type { FormulaFunctionDefinition } from "../function-definition";
import { SpreadsheetError, ErrorType, isError } from "../../core/errors";
import {
  defineVectorizedFormulaFunction,
  type VectorizedFormulaFunctionArgument,
} from "../function-runner";
import { collectNumbers } from "./shared";
import { coerceScalarToNumeric, coerceToNumeric } from "../coercion";
import type { ASTNode } from "../ast";
import type { EvalContext } from "../evaluator";
import { isArrayLikeValue, type FormulaResult } from "../reference-value";
import {
  gammaFn,
  lnGamma,
  regularizedGammaP,
  inverseRegularizedGammaP,
  regularizedIncompleteBeta,
  inverseRegularizedIncompleteBeta,
} from "./special-functions";

// -----------------------------------------------------------------------------
// Core statistical distributions
//
// Deterministic, from-scratch numerics — no external dependencies.
//
// Normal CDF: Abramowitz & Stegun 7.1.26 rational approximation of erf, used as
//   Φ(z) = (1 + erf(z / √2)) / 2.  This gives ~1e-7 accuracy across all z,
//   well within the 6-digit tolerance used by the conformity audit.
// Normal inverse: Peter Acklam's rational-approximation algorithm, accurate to
//   ~1e-9 over p ∈ (0,1).
// Binomial / Poisson: log-space evaluation of the probability mass function
//   (via the Lanczos gammaln) and a forward summation for the cumulative
//   distribution.  Iteration is capped so we never loop forever on pathological
//   inputs.
// -----------------------------------------------------------------------------

const SQRT_2PI = Math.sqrt(2 * Math.PI);
const SQRT_2 = Math.sqrt(2);

// Iteration cap for binomial cumulative sums (in practice Excel supports
// trials up to ~1e5; anything larger risks catastrophic loop cost).
const BINOM_MAX_TRIALS = 1e6;
// Iteration cap for Poisson cumulative sums (mean is unbounded so we cap on x).
const POISSON_MAX_X = 1e6;

// --- Gamma log ---------------------------------------------------------------

function gammaln(x: number): number {
  // Lanczos approximation (g=7, n=9) — identical constants to engineering-bessel.ts.
  const p = [
    0.99999999999980993,
    676.5203681218851,
    -1259.1392167224028,
    771.32342877765313,
    -176.61502916214059,
    12.507343278686905,
    -0.13857109526572012,
    9.9843695780195716e-6,
    1.5056327351493116e-7,
  ];
  x -= 1;
  let a = p[0];
  const t = x + 7 + 0.5;
  for (let i = 1; i < 9; i++) {
    a += p[i] / (x + i);
  }
  return 0.5 * Math.log(2 * Math.PI) + (x + 0.5) * Math.log(t) - t + Math.log(a);
}

function lnFactorial(n: number): number {
  if (n < 2) return 0;
  return gammaln(n + 1);
}

// Log of the binomial coefficient C(n, k).
function lnChoose(n: number, k: number): number {
  if (k < 0 || k > n) return -Infinity;
  if (k === 0 || k === n) return 0;
  return lnFactorial(n) - lnFactorial(k) - lnFactorial(n - k);
}

// --- Error function ---------------------------------------------------------

// Abramowitz & Stegun 7.1.26 rational approximation; accurate to ~1.5e-7.
// Shortcut at x=0 guarantees NORM.S.DIST(0, TRUE) === 0.5 exactly, which
// matters because conformity-audit matrix assertions use strict equality.
function erf(x: number): number {
  if (x === 0) return 0;
  const sign = x < 0 ? -1 : 1;
  const ax = Math.abs(x);
  const p = 0.3275911;
  const a1 = 0.254829592;
  const a2 = -0.284496736;
  const a3 = 1.421413741;
  const a4 = -1.453152027;
  const a5 = 1.061405429;
  const t = 1 / (1 + p * ax);
  const y = 1 - (((((a5 * t + a4) * t) + a3) * t + a2) * t + a1) * t * Math.exp(-ax * ax);
  return sign * y;
}

// --- Standard normal PDF / CDF / inverse -------------------------------------

function normPdf(z: number): number {
  return Math.exp(-0.5 * z * z) / SQRT_2PI;
}

function normCdf(z: number): number {
  return 0.5 * (1 + erf(z / SQRT_2));
}

// Peter Acklam's rational approximation for the inverse of the standard
// normal CDF — accurate to ~1.15e-9 across p ∈ (0, 1).
function normInv(p: number): number | SpreadsheetError {
  if (!Number.isFinite(p) || p <= 0 || p >= 1) {
    return new SpreadsheetError(ErrorType.NUM);
  }

  // Coefficients for the lower tail region.
  const a1 = -3.969683028665376e+01;
  const a2 =  2.209460984245205e+02;
  const a3 = -2.759285104469687e+02;
  const a4 =  1.383577518672690e+02;
  const a5 = -3.066479806614716e+01;
  const a6 =  2.506628277459239e+00;

  const b1 = -5.447609879822406e+01;
  const b2 =  1.615858368580409e+02;
  const b3 = -1.556989798598866e+02;
  const b4 =  6.680131188771972e+01;
  const b5 = -1.328068155288572e+01;

  // Coefficients for the central region.
  const c1 = -7.784894002430293e-03;
  const c2 = -3.223964580411365e-01;
  const c3 = -2.400758277161838e+00;
  const c4 = -2.549732539343734e+00;
  const c5 =  4.374664141464968e+00;
  const c6 =  2.938163982698783e+00;

  const d1 =  7.784695709041462e-03;
  const d2 =  3.224671290700398e-01;
  const d3 =  2.445134137142996e+00;
  const d4 =  3.754408661907416e+00;

  const pLow = 0.02425;
  const pHigh = 1 - pLow;

  let q: number;
  let r: number;

  if (p < pLow) {
    q = Math.sqrt(-2 * Math.log(p));
    return (((((c1 * q + c2) * q + c3) * q + c4) * q + c5) * q + c6)
      / ((((d1 * q + d2) * q + d3) * q + d4) * q + 1);
  }
  if (p <= pHigh) {
    q = p - 0.5;
    r = q * q;
    return (((((a1 * r + a2) * r + a3) * r + a4) * r + a5) * r + a6) * q
      / (((((b1 * r + b2) * r + b3) * r + b4) * r + b5) * r + 1);
  }
  q = Math.sqrt(-2 * Math.log(1 - p));
  return -(((((c1 * q + c2) * q + c3) * q + c4) * q + c5) * q + c6)
    / ((((d1 * q + d2) * q + d3) * q + d4) * q + 1);
}

// --- Binomial ---------------------------------------------------------------

function binomPmf(k: number, n: number, p: number): number {
  if (k < 0 || k > n) return 0;
  // Closed-form edge cases to avoid log(0).
  if (p === 0) return k === 0 ? 1 : 0;
  if (p === 1) return k === n ? 1 : 0;
  const logProb = lnChoose(n, k)
    + k * Math.log(p)
    + (n - k) * Math.log(1 - p);
  return Math.exp(logProb);
}

function binomCdf(k: number, n: number, p: number): number {
  if (k < 0) return 0;
  if (k >= n) return 1;
  let total = 0;
  for (let i = 0; i <= k; i++) {
    total += binomPmf(i, n, p);
  }
  return Math.min(1, total);
}

// --- Poisson ----------------------------------------------------------------

function poissonPmf(k: number, mean: number): number {
  if (k < 0) return 0;
  if (mean === 0) return k === 0 ? 1 : 0;
  const logProb = -mean + k * Math.log(mean) - lnFactorial(k);
  return Math.exp(logProb);
}

function poissonCdf(k: number, mean: number): number {
  if (k < 0) return 0;
  let total = 0;
  for (let i = 0; i <= k; i++) {
    total += poissonPmf(i, mean);
  }
  return Math.min(1, total);
}

// --- Argument helpers -------------------------------------------------------

function isCumulativeTrue(flag: VectorizedFormulaFunctionArgument): boolean {
  if (typeof flag === "boolean") return flag;
  if (typeof flag === "number") return flag !== 0;
  // NumericValue: treat any non-zero numeric as TRUE.
  const n = Number(flag);
  return Number.isFinite(n) ? n !== 0 : false;
}

function ensureFinite(...values: number[]): SpreadsheetError | null {
  for (const v of values) {
    if (!Number.isFinite(v)) return new SpreadsheetError(ErrorType.NUM);
  }
  return null;
}

// --- Shared factory for "two-number + cumulative" family ---------------------

// -----------------------------------------------------------------------------
// Function definitions
// -----------------------------------------------------------------------------

// ---- BINOM.DIST(number_s, trials, probability_s, cumulative) ----
const BINOM_DIST = defineVectorizedFormulaFunction(
  {
    id: "binom.dist",
    canonicalName: "BINOM.DIST",
    category: "statistics",
    aliases: ["BINOMDIST"],
    localizedNames: {
      en: ["BINOM.DIST", "BINOMDIST"],
      fr: ["LOI.BINOMIALE.N", "LOI.BINOMIALE", "BINOM.DIST", "BINOMDIST"],
    },
    parameters: [
      { kind: "strict-approx-number" },
      { kind: "strict-approx-number" },
      { kind: "strict-approx-number" },
      { kind: "approx-number" },
    ],
  },
  (args, ctx): CellValue => {
    const k = Math.trunc(args[0] as number);
    const n = Math.trunc(args[1] as number);
    const p = args[2] as number;
    const cumulative = isCumulativeTrue(args[3]);
    const finiteErr = ensureFinite(k, n, p);
    if (finiteErr) return finiteErr;
    if (n < 0 || n > BINOM_MAX_TRIALS) return new SpreadsheetError(ErrorType.NUM);
    if (p < 0 || p > 1) return new SpreadsheetError(ErrorType.NUM);
    if (k < 0 || k > n) return new SpreadsheetError(ErrorType.NUM);
    const result = cumulative ? binomCdf(k, n, p) : binomPmf(k, n, p);
    return ctx.numeric.fromNumber(result);
  },
);

// ---- BINOM.DIST.RANGE(trials, probability_s, number_s, [number_s2]) ----
const BINOM_DIST_RANGE = defineVectorizedFormulaFunction(
  {
    id: "binom.dist.range",
    canonicalName: "BINOM.DIST.RANGE",
    category: "statistics",
    localizedNames: {
      en: ["BINOM.DIST.RANGE"],
      fr: ["LOI.BINOMIALE.N.PLAGE", "BINOM.DIST.RANGE"],
    },
    parameters: [
      { kind: "strict-approx-number" },
      { kind: "strict-approx-number" },
      { kind: "strict-approx-number" },
      { kind: "scalar", optional: true },
    ],
  },
  (args, ctx): CellValue => {
    const n = Math.trunc(args[0] as number);
    const p = args[1] as number;
    const k1 = Math.trunc(args[2] as number);
    const k2Raw = args[3] as CellValue;

    const finiteErr = ensureFinite(n, p, k1);
    if (finiteErr) return finiteErr;
    if (n < 0 || n > BINOM_MAX_TRIALS) return new SpreadsheetError(ErrorType.NUM);
    if (p < 0 || p > 1) return new SpreadsheetError(ErrorType.NUM);
    if (k1 < 0 || k1 > n) return new SpreadsheetError(ErrorType.NUM);

    let lo = k1;
    let hi = k1;
    if (k2Raw !== null && k2Raw !== undefined) {
      // k2 was provided; coerce the scalar to a finite non-negative integer
      // within [k1, n].
      if (typeof k2Raw === "boolean" || typeof k2Raw === "string") {
        return new SpreadsheetError(ErrorType.VALUE);
      }
      const k2Approx = typeof k2Raw === "number"
        ? k2Raw
        : ctx.numeric.toApproxNumber(k2Raw as any);
      if (!Number.isFinite(k2Approx)) return new SpreadsheetError(ErrorType.NUM);
      const k2 = Math.trunc(k2Approx);
      if (k2 < 0 || k2 > n) return new SpreadsheetError(ErrorType.NUM);
      if (k2 < k1) return new SpreadsheetError(ErrorType.NUM);
      hi = k2;
    }

    let total = 0;
    for (let i = lo; i <= hi; i++) {
      total += binomPmf(i, n, p);
    }
    return ctx.numeric.fromNumber(Math.min(1, total));
  },
);

// ---- BINOM.INV(trials, probability_s, alpha) ----
function binomInvCompute(n: number, p: number, alpha: number): number | SpreadsheetError {
  if (!Number.isFinite(n) || !Number.isFinite(p) || !Number.isFinite(alpha)) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  if (n < 0 || n > BINOM_MAX_TRIALS) return new SpreadsheetError(ErrorType.NUM);
  if (p < 0 || p > 1) return new SpreadsheetError(ErrorType.NUM);
  // Excel rejects the boundary values for alpha.
  if (alpha <= 0 || alpha >= 1) return new SpreadsheetError(ErrorType.NUM);

  let cumulative = 0;
  for (let k = 0; k <= n; k++) {
    cumulative += binomPmf(k, n, p);
    if (cumulative >= alpha) return k;
  }
  return n;
}

const BINOM_INV = defineVectorizedFormulaFunction(
  {
    id: "binom.inv",
    canonicalName: "BINOM.INV",
    category: "statistics",
    aliases: ["CRITBINOM"],
    localizedNames: {
      en: ["BINOM.INV", "CRITBINOM"],
      fr: ["LOI.BINOMIALE.INVERSE", "BINOM.INV", "CRITBINOM"],
    },
    parameters: [
      { kind: "strict-approx-number" },
      { kind: "strict-approx-number" },
      { kind: "strict-approx-number" },
    ],
  },
  (args, ctx): CellValue => {
    const n = Math.trunc(args[0] as number);
    const p = args[1] as number;
    const alpha = args[2] as number;
    const result = binomInvCompute(n, p, alpha);
    if (result instanceof SpreadsheetError) return result;
    return ctx.numeric.fromNumber(result);
  },
);

// ---- EXPON.DIST(x, lambda, cumulative) ----
const EXPON_DIST = defineVectorizedFormulaFunction(
  {
    id: "expon.dist",
    canonicalName: "EXPON.DIST",
    category: "statistics",
    aliases: ["EXPONDIST"],
    localizedNames: {
      en: ["EXPON.DIST", "EXPONDIST"],
      fr: ["LOI.EXPONENTIELLE.N", "LOI.EXPONENTIELLE", "EXPON.DIST", "EXPONDIST"],
    },
    parameters: [
      { kind: "strict-approx-number" },
      { kind: "strict-approx-number" },
      { kind: "approx-number" },
    ],
  },
  (args, ctx): CellValue => {
    const x = args[0] as number;
    const lambda = args[1] as number;
    const cumulative = isCumulativeTrue(args[2]);
    const finiteErr = ensureFinite(x, lambda);
    if (finiteErr) return finiteErr;
    if (x < 0) return new SpreadsheetError(ErrorType.NUM);
    if (lambda <= 0) return new SpreadsheetError(ErrorType.NUM);
    const result = cumulative
      ? 1 - Math.exp(-lambda * x)
      : lambda * Math.exp(-lambda * x);
    return ctx.numeric.fromNumber(result);
  },
);

// ---- NORM.S.DIST(z, cumulative) ----
const NORM_S_DIST = defineVectorizedFormulaFunction(
  {
    id: "norm.s.dist",
    canonicalName: "NORM.S.DIST",
    category: "statistics",
    localizedNames: {
      en: ["NORM.S.DIST"],
      fr: ["LOI.NORMALE.STANDARD.N", "NORM.S.DIST"],
    },
    parameters: [
      { kind: "strict-approx-number" },
      { kind: "approx-number" },
    ],
  },
  (args, ctx): CellValue => {
    const z = args[0] as number;
    const cumulative = isCumulativeTrue(args[1]);
    const finiteErr = ensureFinite(z);
    if (finiteErr) return finiteErr;
    const result = cumulative ? normCdf(z) : normPdf(z);
    return ctx.numeric.fromNumber(result);
  },
);

// ---- NORMSDIST(z) — legacy one-argument always-cumulative form. ----
const NORMSDIST = defineVectorizedFormulaFunction(
  {
    id: "normsdist",
    canonicalName: "NORMSDIST",
    category: "statistics",
    localizedNames: {
      en: ["NORMSDIST"],
      fr: ["LOI.NORMALE.STANDARD", "NORMSDIST"],
    },
    parameters: [{ kind: "strict-approx-number" }],
  },
  (args, ctx): CellValue => {
    const z = args[0] as number;
    if (!Number.isFinite(z)) return new SpreadsheetError(ErrorType.NUM);
    return ctx.numeric.fromNumber(normCdf(z));
  },
);

// ---- NORM.S.INV(probability) ----
const NORM_S_INV = defineVectorizedFormulaFunction(
  {
    id: "norm.s.inv",
    canonicalName: "NORM.S.INV",
    category: "statistics",
    aliases: ["NORMSINV"],
    localizedNames: {
      en: ["NORM.S.INV", "NORMSINV"],
      fr: ["LOI.NORMALE.STANDARD.INVERSE.N", "LOI.NORMALE.STANDARD.INVERSE", "NORM.S.INV", "NORMSINV"],
    },
    parameters: [{ kind: "strict-approx-number" }],
  },
  (args, ctx): CellValue => {
    const p = args[0] as number;
    if (!Number.isFinite(p)) return new SpreadsheetError(ErrorType.NUM);
    const result = normInv(p);
    if (result instanceof SpreadsheetError) return result;
    return ctx.numeric.fromNumber(result);
  },
);

// ---- NORM.DIST(x, mean, standard_dev, cumulative) ----
const NORM_DIST = defineVectorizedFormulaFunction(
  {
    id: "norm.dist",
    canonicalName: "NORM.DIST",
    category: "statistics",
    aliases: ["NORMDIST"],
    localizedNames: {
      en: ["NORM.DIST", "NORMDIST"],
      fr: ["LOI.NORMALE.N", "LOI.NORMALE", "NORM.DIST", "NORMDIST"],
    },
    parameters: [
      { kind: "strict-approx-number" },
      { kind: "strict-approx-number" },
      { kind: "strict-approx-number" },
      { kind: "approx-number" },
    ],
  },
  (args, ctx): CellValue => {
    const x = args[0] as number;
    const mean = args[1] as number;
    const sd = args[2] as number;
    const cumulative = isCumulativeTrue(args[3]);
    const finiteErr = ensureFinite(x, mean, sd);
    if (finiteErr) return finiteErr;
    if (sd <= 0) return new SpreadsheetError(ErrorType.NUM);
    const z = (x - mean) / sd;
    const result = cumulative ? normCdf(z) : normPdf(z) / sd;
    return ctx.numeric.fromNumber(result);
  },
);

// ---- NORM.INV(probability, mean, standard_dev) ----
const NORM_INV = defineVectorizedFormulaFunction(
  {
    id: "norm.inv",
    canonicalName: "NORM.INV",
    category: "statistics",
    aliases: ["NORMINV"],
    localizedNames: {
      en: ["NORM.INV", "NORMINV"],
      fr: ["LOI.NORMALE.INVERSE.N", "LOI.NORMALE.INVERSE", "NORM.INV", "NORMINV"],
    },
    parameters: [
      { kind: "strict-approx-number" },
      { kind: "strict-approx-number" },
      { kind: "strict-approx-number" },
    ],
  },
  (args, ctx): CellValue => {
    const p = args[0] as number;
    const mean = args[1] as number;
    const sd = args[2] as number;
    const finiteErr = ensureFinite(p, mean, sd);
    if (finiteErr) return finiteErr;
    if (sd <= 0) return new SpreadsheetError(ErrorType.NUM);
    const z = normInv(p);
    if (z instanceof SpreadsheetError) return z;
    return ctx.numeric.fromNumber(mean + sd * z);
  },
);

// ---- GAUSS(z) = NORM.S.DIST(z, TRUE) - 0.5 ----
const GAUSS = defineVectorizedFormulaFunction(
  {
    id: "gauss",
    canonicalName: "GAUSS",
    category: "statistics",
    localizedNames: {
      en: ["GAUSS"],
      fr: ["GAUSS"],
    },
    parameters: [{ kind: "strict-approx-number" }],
  },
  (args, ctx): CellValue => {
    const z = args[0] as number;
    if (!Number.isFinite(z)) return new SpreadsheetError(ErrorType.NUM);
    return ctx.numeric.fromNumber(normCdf(z) - 0.5);
  },
);

// ---- PHI(x) = standard normal PDF ----
const PHI = defineVectorizedFormulaFunction(
  {
    id: "phi",
    canonicalName: "PHI",
    category: "statistics",
    localizedNames: {
      en: ["PHI"],
      fr: ["PHI"],
    },
    parameters: [{ kind: "strict-approx-number" }],
  },
  (args, ctx): CellValue => {
    const x = args[0] as number;
    if (!Number.isFinite(x)) return new SpreadsheetError(ErrorType.NUM);
    return ctx.numeric.fromNumber(normPdf(x));
  },
);

// ---- CONFIDENCE.NORM(alpha, standard_dev, size) ----
// Normal-based confidence half-width: Z(1 - alpha/2) * sd / sqrt(size).
// Excel truncates size to an integer. Registered with the legacy CONFIDENCE
// name via aliases so both map to the same FormulaFunctionDefinition.
const CONFIDENCE_NORM = defineVectorizedFormulaFunction(
  {
    id: "confidence.norm",
    canonicalName: "CONFIDENCE.NORM",
    category: "statistics",
    aliases: ["CONFIDENCE"],
    localizedNames: {
      en: ["CONFIDENCE.NORM", "CONFIDENCE"],
      fr: ["INTERVALLE.CONFIANCE.NORMAL", "INTERVALLE.CONFIANCE", "CONFIDENCE.NORM", "CONFIDENCE"],
    },
    parameters: [
      { kind: "strict-approx-number" },
      { kind: "strict-approx-number" },
      { kind: "strict-approx-number" },
    ],
  },
  (args, ctx): CellValue => {
    const alpha = args[0] as number;
    const sd = args[1] as number;
    const sizeRaw = args[2] as number;
    const finiteErr = ensureFinite(alpha, sd, sizeRaw);
    if (finiteErr) return finiteErr;
    if (alpha <= 0 || alpha >= 1) return new SpreadsheetError(ErrorType.NUM);
    if (sd <= 0) return new SpreadsheetError(ErrorType.NUM);
    const size = Math.trunc(sizeRaw);
    if (size < 1) return new SpreadsheetError(ErrorType.NUM);
    const z = normInv(1 - alpha / 2);
    if (z instanceof SpreadsheetError) return z;
    return ctx.numeric.fromNumber((z * sd) / Math.sqrt(size));
  },
);

// ---- CONFIDENCE.T(alpha, standard_dev, size) ----
// Student-t based confidence half-width: T.INV.2T(alpha, size - 1) * sd / √size.
// Excel truncates size to an integer and returns #DIV/0! when the truncated
// size is exactly 1 (because the implied degrees of freedom would be zero).
const CONFIDENCE_T = defineVectorizedFormulaFunction(
  {
    id: "confidence.t",
    canonicalName: "CONFIDENCE.T",
    category: "statistics",
    localizedNames: {
      en: ["CONFIDENCE.T"],
      fr: ["INTERVALLE.CONFIANCE.STUDENT", "CONFIDENCE.T"],
    },
    parameters: [
      { kind: "strict-approx-number" },
      { kind: "strict-approx-number" },
      { kind: "strict-approx-number" },
    ],
  },
  (args, ctx): CellValue => {
    const alpha = args[0] as number;
    const sd = args[1] as number;
    const sizeRaw = args[2] as number;
    const finiteErr = ensureFinite(alpha, sd, sizeRaw);
    if (finiteErr) return finiteErr;
    if (alpha <= 0 || alpha >= 1) return new SpreadsheetError(ErrorType.NUM);
    if (sd <= 0) return new SpreadsheetError(ErrorType.NUM);

    const size = Math.trunc(sizeRaw);
    if (size < 1) return new SpreadsheetError(ErrorType.NUM);
    if (size === 1) return new SpreadsheetError(ErrorType.DIV0);

    const tCritical = tInv2TCompute(alpha, size - 1);
    if (tCritical instanceof SpreadsheetError) return tCritical;
    return ctx.numeric.fromNumber((tCritical * sd) / Math.sqrt(size));
  },
);

// ---- Z.TEST(array, x, [sigma]) ----
// One-tailed z-test probability: 1 - NORM.S.DIST((mean(array) - x) / (sigma/√n), TRUE).
// Sigma defaults to sample stdev of array when omitted. Registered with the
// legacy ZTEST name via aliases.
function zTestImpl(
  args: ASTNode[],
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): FormulaResult {
  if (args.length < 2 || args.length > 3) {
    return new SpreadsheetError(ErrorType.VALUE);
  }

  // Collect the array sample from arg[0].
  const nums = collectNumbers([args[0]], ctx, evaluate);
  if (isError(nums)) return nums;
  if (nums.length === 0) return new SpreadsheetError(ErrorType.NA);

  const sample = nums.map((n) => ctx.numeric.toApproxNumber(n));
  const n = sample.length;
  const mean = sample.reduce((s, v) => s + v, 0) / n;

  // Evaluate the hypothesized mean x (scalar).
  const xValue = evaluate(args[1], ctx);
  if (isError(xValue)) return xValue;
  const xNumeric = coerceToNumeric(xValue, ctx.numeric);
  if (isError(xNumeric)) return xNumeric;
  const x = ctx.numeric.toApproxNumber(xNumeric);
  if (!Number.isFinite(x)) return new SpreadsheetError(ErrorType.NUM);

  // Resolve sigma: provided scalar or sample stdev (n-1 denom).
  let sigma: number;
  const sigmaArg = args[2];
  if (!sigmaArg || sigmaArg.type === "omitted") {
    if (n < 2) return new SpreadsheetError(ErrorType.DIV0);
    let ss = 0;
    for (const v of sample) ss += (v - mean) ** 2;
    const variance = ss / (n - 1);
    sigma = Math.sqrt(variance);
    if (sigma === 0) return new SpreadsheetError(ErrorType.DIV0);
  } else {
    const sigmaValue = evaluate(sigmaArg, ctx);
    if (isError(sigmaValue)) return sigmaValue;
    const sigmaNumeric = coerceToNumeric(sigmaValue, ctx.numeric);
    if (isError(sigmaNumeric)) return sigmaNumeric;
    sigma = ctx.numeric.toApproxNumber(sigmaNumeric);
    if (!Number.isFinite(sigma)) return new SpreadsheetError(ErrorType.NUM);
    if (sigma === 0) return new SpreadsheetError(ErrorType.DIV0);
    if (sigma < 0) return new SpreadsheetError(ErrorType.NUM);
  }

  const z = (mean - x) / (sigma / Math.sqrt(n));
  return ctx.numeric.fromNumber(1 - normCdf(z));
}

const Z_TEST: FormulaFunctionDefinition = {
  id: "z.test",
  canonicalName: "Z.TEST",
  category: "statistics",
  aliases: ["ZTEST"],
  localizedNames: {
    en: ["Z.TEST", "ZTEST"],
    fr: ["Z.TEST", "ZTEST"],
  },
  impl: zTestImpl,
};

// ---- POISSON.DIST(x, mean, cumulative) ----
const POISSON_DIST = defineVectorizedFormulaFunction(
  {
    id: "poisson.dist",
    canonicalName: "POISSON.DIST",
    category: "statistics",
    aliases: ["POISSON"],
    localizedNames: {
      en: ["POISSON.DIST", "POISSON"],
      fr: ["LOI.POISSON.N", "LOI.POISSON", "POISSON.DIST", "POISSON"],
    },
    parameters: [
      { kind: "strict-approx-number" },
      { kind: "strict-approx-number" },
      { kind: "approx-number" },
    ],
  },
  (args, ctx): CellValue => {
    const kRaw = args[0] as number;
    const mean = args[1] as number;
    const cumulative = isCumulativeTrue(args[2]);
    const finiteErr = ensureFinite(kRaw, mean);
    if (finiteErr) return finiteErr;
    if (mean < 0) return new SpreadsheetError(ErrorType.NUM);
    const k = Math.trunc(kRaw);
    if (k < 0) return new SpreadsheetError(ErrorType.NUM);
    if (k > POISSON_MAX_X) return new SpreadsheetError(ErrorType.NUM);
    const result = cumulative ? poissonCdf(k, mean) : poissonPmf(k, mean);
    return ctx.numeric.fromNumber(result);
  },
);

// -----------------------------------------------------------------------------
// Beta / Gamma distributions (batch 35)
// -----------------------------------------------------------------------------

// ---- GAMMA(x) — Γ(x) ----
const GAMMA = defineVectorizedFormulaFunction(
  {
    id: "gamma",
    canonicalName: "GAMMA",
    category: "statistics",
    localizedNames: {
      en: ["GAMMA"],
      fr: ["GAMMA"],
    },
    parameters: [{ kind: "strict-approx-number" }],
  },
  (args, ctx): CellValue => {
    const x = args[0] as number;
    if (!Number.isFinite(x)) return new SpreadsheetError(ErrorType.NUM);
    // Excel's GAMMA is undefined at 0 and at negative integers (poles).
    if (x === 0) return new SpreadsheetError(ErrorType.NUM);
    if (x < 0 && Number.isInteger(x)) return new SpreadsheetError(ErrorType.NUM);
    const result = gammaFn(x);
    if (!Number.isFinite(result)) return new SpreadsheetError(ErrorType.NUM);
    return ctx.numeric.fromNumber(result);
  },
);

// Gamma density at x with shape alpha and scale beta.
function gammaPdf(x: number, alpha: number, beta: number): number {
  if (x < 0) return NaN;
  if (x === 0) {
    if (alpha < 1) return Infinity;
    if (alpha === 1) return 1 / beta;
    return 0;
  }
  const logPdf =
    (alpha - 1) * Math.log(x) -
    x / beta -
    alpha * Math.log(beta) -
    lnGamma(alpha);
  return Math.exp(logPdf);
}

// Shared compute for GAMMA.DIST / GAMMADIST with explicit cumulative flag.
function gammaDistCompute(
  x: number,
  alpha: number,
  beta: number,
  cumulative: boolean,
): number | SpreadsheetError {
  if (
    !Number.isFinite(x) ||
    !Number.isFinite(alpha) ||
    !Number.isFinite(beta)
  ) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  if (x < 0 || alpha <= 0 || beta <= 0) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  const value = cumulative
    ? regularizedGammaP(alpha, x / beta)
    : gammaPdf(x, alpha, beta);
  if (!Number.isFinite(value)) return new SpreadsheetError(ErrorType.NUM);
  return value;
}

// ---- GAMMA.DIST(x, alpha, beta, cumulative) ----
const GAMMA_DIST = defineVectorizedFormulaFunction(
  {
    id: "gamma.dist",
    canonicalName: "GAMMA.DIST",
    category: "statistics",
    aliases: ["GAMMADIST"],
    localizedNames: {
      en: ["GAMMA.DIST", "GAMMADIST"],
      fr: ["LOI.GAMMA.N", "LOI.GAMMA", "GAMMA.DIST", "GAMMADIST"],
    },
    parameters: [
      { kind: "strict-approx-number" },
      { kind: "strict-approx-number" },
      { kind: "strict-approx-number" },
      { kind: "approx-number" },
    ],
  },
  (args, ctx): CellValue => {
    const x = args[0] as number;
    const alpha = args[1] as number;
    const beta = args[2] as number;
    const cumulative = isCumulativeTrue(args[3]);
    const result = gammaDistCompute(x, alpha, beta, cumulative);
    if (result instanceof SpreadsheetError) return result;
    return ctx.numeric.fromNumber(result);
  },
);

function gammaInvCompute(
  p: number,
  alpha: number,
  beta: number,
): number | SpreadsheetError {
  if (
    !Number.isFinite(p) ||
    !Number.isFinite(alpha) ||
    !Number.isFinite(beta)
  ) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  if (p < 0 || p >= 1) return new SpreadsheetError(ErrorType.NUM);
  if (alpha <= 0 || beta <= 0) return new SpreadsheetError(ErrorType.NUM);
  if (p === 0) return 0;
  const z = inverseRegularizedGammaP(alpha, p);
  if (!Number.isFinite(z)) return new SpreadsheetError(ErrorType.NA);
  return z * beta;
}

// ---- GAMMA.INV(probability, alpha, beta) ----
const GAMMA_INV = defineVectorizedFormulaFunction(
  {
    id: "gamma.inv",
    canonicalName: "GAMMA.INV",
    category: "statistics",
    aliases: ["GAMMAINV"],
    localizedNames: {
      en: ["GAMMA.INV", "GAMMAINV"],
      fr: ["LOI.GAMMA.INVERSE.N", "LOI.GAMMA.INVERSE", "GAMMA.INV", "GAMMAINV"],
    },
    parameters: [
      { kind: "strict-approx-number" },
      { kind: "strict-approx-number" },
      { kind: "strict-approx-number" },
    ],
  },
  (args, ctx): CellValue => {
    const p = args[0] as number;
    const alpha = args[1] as number;
    const beta = args[2] as number;
    const result = gammaInvCompute(p, alpha, beta);
    if (result instanceof SpreadsheetError) return result;
    return ctx.numeric.fromNumber(result);
  },
);

// Shared compute for BETA.DIST (with cumulative) and BETADIST (CDF only) on
// the interval [a, b]. Returns a number or SpreadsheetError.
function betaDistCompute(
  x: number,
  alpha: number,
  beta: number,
  cumulative: boolean,
  A: number,
  B: number,
): number | SpreadsheetError {
  if (
    !Number.isFinite(x) ||
    !Number.isFinite(alpha) ||
    !Number.isFinite(beta) ||
    !Number.isFinite(A) ||
    !Number.isFinite(B)
  ) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  if (alpha <= 0 || beta <= 0) return new SpreadsheetError(ErrorType.NUM);
  if (A >= B) return new SpreadsheetError(ErrorType.NUM);
  if (x < A || x > B) return new SpreadsheetError(ErrorType.NUM);
  const span = B - A;
  const z = (x - A) / span;
  if (cumulative) {
    const cdf = regularizedIncompleteBeta(z, alpha, beta);
    if (!Number.isFinite(cdf)) return new SpreadsheetError(ErrorType.NUM);
    return cdf;
  }
  // Density on [A, B] = standard-Beta pdf(z) / (B - A).
  if (z === 0) {
    if (alpha < 1) return Infinity;
    if (alpha === 1) return beta / span;
    return 0;
  }
  if (z === 1) {
    if (beta < 1) return Infinity;
    if (beta === 1) return alpha / span;
    return 0;
  }
  const logBab = lnGamma(alpha + beta) - lnGamma(alpha) - lnGamma(beta);
  const logPdf =
    logBab + (alpha - 1) * Math.log(z) + (beta - 1) * Math.log(1 - z);
  const pdfStd = Math.exp(logPdf);
  if (!Number.isFinite(pdfStd)) return new SpreadsheetError(ErrorType.NUM);
  return pdfStd / span;
}

// ---- BETA.DIST(x, alpha, beta, cumulative, [A], [B]) ----
const BETA_DIST = defineVectorizedFormulaFunction(
  {
    id: "beta.dist",
    canonicalName: "BETA.DIST",
    category: "statistics",
    localizedNames: {
      en: ["BETA.DIST"],
      fr: ["LOI.BETA.N", "BETA.DIST"],
    },
    parameters: [
      { kind: "strict-approx-number" },
      { kind: "strict-approx-number" },
      { kind: "strict-approx-number" },
      { kind: "approx-number" },
      { kind: "approx-number", optional: true, defaultValue: 0 },
      { kind: "approx-number", optional: true, defaultValue: 1 },
    ],
  },
  (args, ctx): CellValue => {
    const x = args[0] as number;
    const alpha = args[1] as number;
    const beta = args[2] as number;
    const cumulative = isCumulativeTrue(args[3]);
    const A = args[4] as number;
    const B = args[5] as number;
    const result = betaDistCompute(x, alpha, beta, cumulative, A, B);
    if (result instanceof SpreadsheetError) return result;
    return ctx.numeric.fromNumber(result);
  },
);

// ---- BETADIST(x, alpha, beta, [A], [B]) — legacy CDF-only wrapper ----
const BETADIST = defineVectorizedFormulaFunction(
  {
    id: "betadist",
    canonicalName: "BETADIST",
    category: "statistics",
    localizedNames: {
      en: ["BETADIST"],
      fr: ["LOI.BETA", "BETADIST"],
    },
    parameters: [
      { kind: "strict-approx-number" },
      { kind: "strict-approx-number" },
      { kind: "strict-approx-number" },
      { kind: "approx-number", optional: true, defaultValue: 0 },
      { kind: "approx-number", optional: true, defaultValue: 1 },
    ],
  },
  (args, ctx): CellValue => {
    const x = args[0] as number;
    const alpha = args[1] as number;
    const beta = args[2] as number;
    const A = args[3] as number;
    const B = args[4] as number;
    // BETADIST has no cumulative flag — always CDF.
    const result = betaDistCompute(x, alpha, beta, true, A, B);
    if (result instanceof SpreadsheetError) return result;
    return ctx.numeric.fromNumber(result);
  },
);

function betaInvCompute(
  p: number,
  alpha: number,
  beta: number,
  A: number,
  B: number,
): number | SpreadsheetError {
  if (
    !Number.isFinite(p) ||
    !Number.isFinite(alpha) ||
    !Number.isFinite(beta) ||
    !Number.isFinite(A) ||
    !Number.isFinite(B)
  ) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  if (alpha <= 0 || beta <= 0) return new SpreadsheetError(ErrorType.NUM);
  if (A >= B) return new SpreadsheetError(ErrorType.NUM);
  // MS doc: 0 < probability ≤ 1. p = 1 maps to the upper endpoint; p ≤ 0 is invalid.
  if (p <= 0 || p > 1) return new SpreadsheetError(ErrorType.NUM);
  if (p === 1) return B;
  const z = inverseRegularizedIncompleteBeta(p, alpha, beta);
  if (!Number.isFinite(z)) return new SpreadsheetError(ErrorType.NA);
  return A + (B - A) * z;
}

// ---- BETA.INV(probability, alpha, beta, [A], [B]) ----
const BETA_INV = defineVectorizedFormulaFunction(
  {
    id: "beta.inv",
    canonicalName: "BETA.INV",
    category: "statistics",
    aliases: ["BETAINV"],
    localizedNames: {
      en: ["BETA.INV", "BETAINV"],
      fr: ["BETA.INVERSE.N", "BETA.INVERSE", "BETA.INV", "BETAINV"],
    },
    parameters: [
      { kind: "strict-approx-number" },
      { kind: "strict-approx-number" },
      { kind: "strict-approx-number" },
      { kind: "approx-number", optional: true, defaultValue: 0 },
      { kind: "approx-number", optional: true, defaultValue: 1 },
    ],
  },
  (args, ctx): CellValue => {
    const p = args[0] as number;
    const alpha = args[1] as number;
    const beta = args[2] as number;
    const A = args[3] as number;
    const B = args[4] as number;
    const result = betaInvCompute(p, alpha, beta, A, B);
    if (result instanceof SpreadsheetError) return result;
    return ctx.numeric.fromNumber(result);
  },
);

// -----------------------------------------------------------------------------
// Chi-square / F distributions (batch 37)
// -----------------------------------------------------------------------------

// Chi-square pdf at x ≥ 0 with k degrees of freedom.
// f(x) = x^(k/2 - 1) · exp(-x/2) / (2^(k/2) · Γ(k/2)) — evaluated via logs.
function chiSquarePdf(x: number, k: number): number {
  if (x < 0) return NaN;
  if (x === 0) {
    if (k < 2) return Infinity;
    if (k === 2) return 0.5;
    return 0;
  }
  const logPdf =
    (k / 2 - 1) * Math.log(x) -
    x / 2 -
    (k / 2) * Math.log(2) -
    lnGamma(k / 2);
  return Math.exp(logPdf);
}

function chiSquareDistCompute(
  x: number,
  df: number,
  cumulative: boolean,
): number | SpreadsheetError {
  if (!Number.isFinite(x) || !Number.isFinite(df)) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  if (x < 0) return new SpreadsheetError(ErrorType.NUM);
  if (df < 1) return new SpreadsheetError(ErrorType.NUM);
  const value = cumulative
    ? regularizedGammaP(df / 2, x / 2)
    : chiSquarePdf(x, df);
  if (!Number.isFinite(value)) return new SpreadsheetError(ErrorType.NUM);
  return value;
}

// ---- CHISQ.DIST(x, deg_freedom, cumulative) ----
const CHISQ_DIST = defineVectorizedFormulaFunction(
  {
    id: "chisq.dist",
    canonicalName: "CHISQ.DIST",
    category: "statistics",
    localizedNames: {
      en: ["CHISQ.DIST"],
      fr: ["LOI.KHIDEUX.N", "CHISQ.DIST"],
    },
    parameters: [
      { kind: "strict-approx-number" },
      { kind: "count" },
      { kind: "approx-number" },
    ],
  },
  (args, ctx): CellValue => {
    const x = args[0] as number;
    const df = args[1] as number;
    const cumulative = isCumulativeTrue(args[2]);
    const result = chiSquareDistCompute(x, df, cumulative);
    if (result instanceof SpreadsheetError) return result;
    return ctx.numeric.fromNumber(result);
  },
);

// ---- CHISQ.DIST.RT(x, deg_freedom) — right-tail CDF ----
// Primary implementation; CHIDIST is registered as an alias.
const CHISQ_DIST_RT = defineVectorizedFormulaFunction(
  {
    id: "chisq.dist.rt",
    canonicalName: "CHISQ.DIST.RT",
    category: "statistics",
    aliases: ["CHIDIST"],
    localizedNames: {
      en: ["CHISQ.DIST.RT", "CHIDIST"],
      fr: ["LOI.KHIDEUX.DROITE", "CHISQ.DIST.RT", "LOI.KHIDEUX", "CHIDIST"],
    },
    parameters: [
      { kind: "strict-approx-number" },
      { kind: "count" },
    ],
  },
  (args, ctx): CellValue => {
    const x = args[0] as number;
    const df = args[1] as number;
    if (!Number.isFinite(x) || !Number.isFinite(df)) {
      return new SpreadsheetError(ErrorType.NUM);
    }
    if (x < 0) return new SpreadsheetError(ErrorType.NUM);
    if (df < 1) return new SpreadsheetError(ErrorType.NUM);
    const cdf = regularizedGammaP(df / 2, x / 2);
    if (!Number.isFinite(cdf)) return new SpreadsheetError(ErrorType.NUM);
    return ctx.numeric.fromNumber(1 - cdf);
  },
);

function chiSquareInvCompute(
  p: number,
  df: number,
): number | SpreadsheetError {
  if (!Number.isFinite(p) || !Number.isFinite(df)) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  if (df < 1) return new SpreadsheetError(ErrorType.NUM);
  // Excel left-tail inverse accepts p ∈ [0, 1).
  if (p < 0 || p >= 1) return new SpreadsheetError(ErrorType.NUM);
  if (p === 0) return 0;
  const z = inverseRegularizedGammaP(df / 2, p);
  if (!Number.isFinite(z)) return new SpreadsheetError(ErrorType.NA);
  return 2 * z;
}

// ---- CHISQ.INV(probability, deg_freedom) — inverse left-tail CDF ----
const CHISQ_INV = defineVectorizedFormulaFunction(
  {
    id: "chisq.inv",
    canonicalName: "CHISQ.INV",
    category: "statistics",
    localizedNames: {
      en: ["CHISQ.INV"],
      fr: ["LOI.KHIDEUX.INVERSE.N", "CHISQ.INV"],
    },
    parameters: [
      { kind: "strict-approx-number" },
      { kind: "count" },
    ],
  },
  (args, ctx): CellValue => {
    const p = args[0] as number;
    const df = args[1] as number;
    const result = chiSquareInvCompute(p, df);
    if (result instanceof SpreadsheetError) return result;
    return ctx.numeric.fromNumber(result);
  },
);

// ---- CHISQ.INV.RT(probability, deg_freedom) — inverse right-tail CDF ----
// Primary implementation; CHIINV is registered as an alias.
const CHISQ_INV_RT = defineVectorizedFormulaFunction(
  {
    id: "chisq.inv.rt",
    canonicalName: "CHISQ.INV.RT",
    category: "statistics",
    aliases: ["CHIINV"],
    localizedNames: {
      en: ["CHISQ.INV.RT", "CHIINV"],
      fr: ["LOI.KHIDEUX.INVERSE.DROITE", "CHISQ.INV.RT", "LOI.KHIDEUX.INVERSE", "CHIINV"],
    },
    parameters: [
      { kind: "strict-approx-number" },
      { kind: "count" },
    ],
  },
  (args, ctx): CellValue => {
    const p = args[0] as number;
    const df = args[1] as number;
    if (!Number.isFinite(p) || !Number.isFinite(df)) {
      return new SpreadsheetError(ErrorType.NUM);
    }
    if (df < 1) return new SpreadsheetError(ErrorType.NUM);
    // Right-tail inverse accepts p ∈ (0, 1].
    if (p <= 0 || p > 1) return new SpreadsheetError(ErrorType.NUM);
    // Map to left-tail: CHISQ.INV.RT(p) = CHISQ.INV(1 - p).
    const result = chiSquareInvCompute(1 - p, df);
    if (result instanceof SpreadsheetError) return result;
    return ctx.numeric.fromNumber(result);
  },
);

// Collect a 2D grid of cell values from a single arg, along with its
// dimensions.  Returns a grid, width, height triple or a SpreadsheetError.
type Collected = { grid: CellValue[][]; width: number; height: number };
function collectRangeGrid(
  arg: ASTNode,
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): Collected | SpreadsheetError {
  // Direct range node — read grid straight from the context.
  if (arg.type === "range") {
    const minRow = Math.min(arg.start.row, arg.end.row);
    const maxRow = Math.max(arg.start.row, arg.end.row);
    const minCol = Math.min(arg.start.col, arg.end.col);
    const maxCol = Math.max(arg.start.col, arg.end.col);
    const grid = ctx.getRangeValues(
      arg.start.sheet ?? ctx.currentSheet,
      minRow, minCol, maxRow, maxCol,
    );
    return {
      grid,
      width: maxCol - minCol + 1,
      height: maxRow - minRow + 1,
    };
  }
  const value = evaluate(arg, ctx);
  if (isError(value)) return value;
  if (isArrayLikeValue(value)) {
    return { grid: value.values, width: value.width, height: value.height };
  }
  // Scalar: treat as a 1x1 grid.
  return { grid: [[value as CellValue]], width: 1, height: 1 };
}

// Extract numeric values from a 2D grid.  Skips blanks and text (like other
// statistical functions).  Returns SpreadsheetError on first error cell or
// non-numeric/non-blank value that cannot coerce.
function gridToNumbers(
  grid: CellValue[][],
  ctx: EvalContext,
): number[] | SpreadsheetError {
  const nums: number[] = [];
  for (const row of grid) {
    for (const cell of row) {
      if (isError(cell)) return cell;
      if (cell === null || cell === "") continue;
      if (typeof cell === "string") continue;
      const numeric = coerceScalarToNumeric(cell, ctx.numeric);
      if (isError(numeric)) return numeric;
      nums.push(ctx.numeric.toApproxNumber(numeric));
    }
  }
  return nums;
}

// CHISQ.TEST(actual_range, expected_range) — chi-square goodness-of-fit p-value.
function chiSquareTestImpl(
  args: ASTNode[],
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): FormulaResult {
  if (args.length !== 2) return new SpreadsheetError(ErrorType.VALUE);

  const a = collectRangeGrid(args[0], ctx, evaluate);
  if (isError(a)) return a;
  const b = collectRangeGrid(args[1], ctx, evaluate);
  if (isError(b)) return b;

  if (a.width !== b.width || a.height !== b.height) {
    return new SpreadsheetError(ErrorType.NA);
  }

  // Walk both grids in lock-step so observed/expected are paired by cell.
  let chi2 = 0;
  let n = 0;
  for (let r = 0; r < a.height; r++) {
    for (let c = 0; c < a.width; c++) {
      const ao = a.grid[r]?.[c] ?? null;
      const bo = b.grid[r]?.[c] ?? null;
      if (isError(ao)) return ao;
      if (isError(bo)) return bo;
      const aBlank = ao === null || ao === "" || typeof ao === "string";
      const bBlank = bo === null || bo === "" || typeof bo === "string";
      if (aBlank || bBlank) continue;
      const an = coerceScalarToNumeric(ao, ctx.numeric);
      if (isError(an)) return an;
      const bn = coerceScalarToNumeric(bo, ctx.numeric);
      if (isError(bn)) return bn;
      const av = ctx.numeric.toApproxNumber(an);
      const bv = ctx.numeric.toApproxNumber(bn);
      if (bv === 0) return new SpreadsheetError(ErrorType.DIV0);
      chi2 += ((av - bv) * (av - bv)) / bv;
      n += 1;
    }
  }

  if (n === 0) return new SpreadsheetError(ErrorType.NA);

  // Degrees of freedom depend on the input shape.
  const rows = a.height;
  const cols = a.width;
  let df: number;
  if (rows === 1 || cols === 1) {
    df = n - 1;
  } else {
    df = (rows - 1) * (cols - 1);
  }
  if (df < 1) return new SpreadsheetError(ErrorType.NA);

  const p = 1 - regularizedGammaP(df / 2, chi2 / 2);
  if (!Number.isFinite(p)) return new SpreadsheetError(ErrorType.NUM);
  return ctx.numeric.fromNumber(p);
}

const CHISQ_TEST: FormulaFunctionDefinition = {
  id: "chisq.test",
  canonicalName: "CHISQ.TEST",
  category: "statistics",
  aliases: ["CHITEST"],
  localizedNames: {
    en: ["CHISQ.TEST", "CHITEST"],
    fr: ["CHISQ.TEST", "TEST.KHIDEUX", "CHITEST"],
  },
  impl: chiSquareTestImpl,
};

// --- F distribution --------------------------------------------------------

// F pdf via logs for stability.
// f(x) = Γ((d1+d2)/2) / (Γ(d1/2)·Γ(d2/2)) · (d1/d2)^(d1/2) · x^(d1/2 - 1)
//      / (1 + d1·x/d2)^((d1+d2)/2)
function fPdf(x: number, d1: number, d2: number): number {
  if (x < 0) return NaN;
  if (x === 0) {
    if (d1 < 2) return Infinity;
    if (d1 === 2) return 1;
    return 0;
  }
  const logC = lnGamma((d1 + d2) / 2) - lnGamma(d1 / 2) - lnGamma(d2 / 2);
  const logPdf =
    logC +
    (d1 / 2) * Math.log(d1 / d2) +
    (d1 / 2 - 1) * Math.log(x) -
    ((d1 + d2) / 2) * Math.log(1 + (d1 * x) / d2);
  return Math.exp(logPdf);
}

function fDistCdf(x: number, d1: number, d2: number): number {
  if (x <= 0) return 0;
  // F-to-Beta transform: P(F ≤ x) = I_t(d1/2, d2/2) with t = d1·x / (d1·x + d2).
  const t = (d1 * x) / (d1 * x + d2);
  return regularizedIncompleteBeta(t, d1 / 2, d2 / 2);
}

function fDistCompute(
  x: number,
  d1: number,
  d2: number,
  cumulative: boolean,
): number | SpreadsheetError {
  if (!Number.isFinite(x) || !Number.isFinite(d1) || !Number.isFinite(d2)) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  if (x < 0) return new SpreadsheetError(ErrorType.NUM);
  if (d1 < 1 || d2 < 1) return new SpreadsheetError(ErrorType.NUM);
  const value = cumulative ? fDistCdf(x, d1, d2) : fPdf(x, d1, d2);
  if (!Number.isFinite(value)) return new SpreadsheetError(ErrorType.NUM);
  return value;
}

// ---- F.DIST(x, deg_freedom1, deg_freedom2, cumulative) ----
const F_DIST = defineVectorizedFormulaFunction(
  {
    id: "f.dist",
    canonicalName: "F.DIST",
    category: "statistics",
    localizedNames: {
      en: ["F.DIST"],
      fr: ["LOI.F.N", "F.DIST"],
    },
    parameters: [
      { kind: "strict-approx-number" },
      { kind: "count" },
      { kind: "count" },
      { kind: "approx-number" },
    ],
  },
  (args, ctx): CellValue => {
    const x = args[0] as number;
    const d1 = args[1] as number;
    const d2 = args[2] as number;
    const cumulative = isCumulativeTrue(args[3]);
    const result = fDistCompute(x, d1, d2, cumulative);
    if (result instanceof SpreadsheetError) return result;
    return ctx.numeric.fromNumber(result);
  },
);

// ---- F.DIST.RT(x, deg_freedom1, deg_freedom2) — right-tail CDF ----
// Primary implementation; FDIST is registered as an alias.
const F_DIST_RT = defineVectorizedFormulaFunction(
  {
    id: "f.dist.rt",
    canonicalName: "F.DIST.RT",
    category: "statistics",
    aliases: ["FDIST"],
    localizedNames: {
      en: ["F.DIST.RT", "FDIST"],
      fr: ["LOI.F.DROITE", "F.DIST.RT", "LOI.F", "FDIST"],
    },
    parameters: [
      { kind: "strict-approx-number" },
      { kind: "count" },
      { kind: "count" },
    ],
  },
  (args, ctx): CellValue => {
    const x = args[0] as number;
    const d1 = args[1] as number;
    const d2 = args[2] as number;
    if (
      !Number.isFinite(x) ||
      !Number.isFinite(d1) ||
      !Number.isFinite(d2)
    ) {
      return new SpreadsheetError(ErrorType.NUM);
    }
    if (x < 0) return new SpreadsheetError(ErrorType.NUM);
    if (d1 < 1 || d2 < 1) return new SpreadsheetError(ErrorType.NUM);
    const cdf = fDistCdf(x, d1, d2);
    if (!Number.isFinite(cdf)) return new SpreadsheetError(ErrorType.NUM);
    return ctx.numeric.fromNumber(1 - cdf);
  },
);

function fInvCompute(
  p: number,
  d1: number,
  d2: number,
): number | SpreadsheetError {
  if (!Number.isFinite(p) || !Number.isFinite(d1) || !Number.isFinite(d2)) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  if (d1 < 1 || d2 < 1) return new SpreadsheetError(ErrorType.NUM);
  // Left-tail inverse accepts p ∈ [0, 1).
  if (p < 0 || p >= 1) return new SpreadsheetError(ErrorType.NUM);
  if (p === 0) return 0;
  const y = inverseRegularizedIncompleteBeta(p, d1 / 2, d2 / 2);
  if (!Number.isFinite(y) || y >= 1) return new SpreadsheetError(ErrorType.NA);
  return (d2 * y) / (d1 * (1 - y));
}

// ---- F.INV(probability, deg_freedom1, deg_freedom2) — inverse left-tail ----
const F_INV = defineVectorizedFormulaFunction(
  {
    id: "f.inv",
    canonicalName: "F.INV",
    category: "statistics",
    localizedNames: {
      en: ["F.INV"],
      fr: ["INVERSE.LOI.F.N", "F.INV"],
    },
    parameters: [
      { kind: "strict-approx-number" },
      { kind: "count" },
      { kind: "count" },
    ],
  },
  (args, ctx): CellValue => {
    const p = args[0] as number;
    const d1 = args[1] as number;
    const d2 = args[2] as number;
    const result = fInvCompute(p, d1, d2);
    if (result instanceof SpreadsheetError) return result;
    return ctx.numeric.fromNumber(result);
  },
);

// ---- F.INV.RT(probability, deg_freedom1, deg_freedom2) — inverse right-tail ----
// Primary implementation; FINV is registered as an alias.
const F_INV_RT = defineVectorizedFormulaFunction(
  {
    id: "f.inv.rt",
    canonicalName: "F.INV.RT",
    category: "statistics",
    aliases: ["FINV"],
    localizedNames: {
      en: ["F.INV.RT", "FINV"],
      fr: ["INVERSE.LOI.F.DROITE", "F.INV.RT", "INVERSE.LOI.F", "FINV"],
    },
    parameters: [
      { kind: "strict-approx-number" },
      { kind: "count" },
      { kind: "count" },
    ],
  },
  (args, ctx): CellValue => {
    const p = args[0] as number;
    const d1 = args[1] as number;
    const d2 = args[2] as number;
    if (!Number.isFinite(p) || !Number.isFinite(d1) || !Number.isFinite(d2)) {
      return new SpreadsheetError(ErrorType.NUM);
    }
    if (d1 < 1 || d2 < 1) return new SpreadsheetError(ErrorType.NUM);
    // Right-tail inverse accepts p ∈ (0, 1].
    if (p <= 0 || p > 1) return new SpreadsheetError(ErrorType.NUM);
    const result = fInvCompute(1 - p, d1, d2);
    if (result instanceof SpreadsheetError) return result;
    return ctx.numeric.fromNumber(result);
  },
);

// F.TEST(array1, array2) — two-tailed F-test p-value.
// p = 2·min(CDF(ratio), 1 − CDF(ratio)) with ratio = VAR.S(a1)/VAR.S(a2),
// df1 = n1 − 1, df2 = n2 − 1.
function fTestImpl(
  args: ASTNode[],
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): FormulaResult {
  if (args.length !== 2) return new SpreadsheetError(ErrorType.VALUE);

  const aGrid = collectRangeGrid(args[0], ctx, evaluate);
  if (isError(aGrid)) return aGrid;
  const bGrid = collectRangeGrid(args[1], ctx, evaluate);
  if (isError(bGrid)) return bGrid;

  const aNums = gridToNumbers(aGrid.grid, ctx);
  if (isError(aNums)) return aNums;
  const bNums = gridToNumbers(bGrid.grid, ctx);
  if (isError(bNums)) return bNums;

  if (aNums.length < 2 || bNums.length < 2) {
    return new SpreadsheetError(ErrorType.DIV0);
  }

  const meanA = aNums.reduce((s, x) => s + x, 0) / aNums.length;
  const meanB = bNums.reduce((s, x) => s + x, 0) / bNums.length;
  const varA = aNums.reduce((s, x) => s + (x - meanA) ** 2, 0) / (aNums.length - 1);
  const varB = bNums.reduce((s, x) => s + (x - meanB) ** 2, 0) / (bNums.length - 1);
  if (varA === 0 || varB === 0) return new SpreadsheetError(ErrorType.DIV0);

  const ratio = varA / varB;
  const d1 = aNums.length - 1;
  const d2 = bNums.length - 1;
  const cdf = fDistCdf(ratio, d1, d2);
  if (!Number.isFinite(cdf)) return new SpreadsheetError(ErrorType.NUM);
  const p = 2 * Math.min(cdf, 1 - cdf);
  return ctx.numeric.fromNumber(p);
}

const F_TEST: FormulaFunctionDefinition = {
  id: "f.test",
  canonicalName: "F.TEST",
  category: "statistics",
  aliases: ["FTEST"],
  localizedNames: {
    en: ["F.TEST", "FTEST"],
    fr: ["F.TEST", "TEST.F", "FTEST"],
  },
  impl: fTestImpl,
};

// -----------------------------------------------------------------------------
// T-distribution / Lognormal / Discrete distributions (batch 38)
// -----------------------------------------------------------------------------

// Student's t PDF via logs for stability.
// f(x;df) = Γ((df+1)/2) / (√(df·π)·Γ(df/2)) · (1 + x²/df)^(-(df+1)/2)
function tPdf(x: number, df: number): number {
  const logC =
    lnGamma((df + 1) / 2) - lnGamma(df / 2) - 0.5 * Math.log(df * Math.PI);
  const logPdf = logC - ((df + 1) / 2) * Math.log(1 + (x * x) / df);
  return Math.exp(logPdf);
}

// Student's t left-tail CDF via the T-to-Beta transform.
// For t ≥ 0: P(T ≤ t) = 1 - 0.5·I_{df/(df+t²)}(df/2, 1/2)
// For t <  0: P(T ≤ t) =     0.5·I_{df/(df+t²)}(df/2, 1/2)
function tCdf(x: number, df: number): number {
  if (x === 0) return 0.5;
  const z = df / (df + x * x);
  const half = 0.5 * regularizedIncompleteBeta(z, df / 2, 0.5);
  return x > 0 ? 1 - half : half;
}

// Two-tailed t probability: P(|T| > x) for x ≥ 0.
function tTwoTailed(x: number, df: number): number {
  const z = df / (df + x * x);
  return regularizedIncompleteBeta(z, df / 2, 0.5);
}

// Left-tail inverse via bisection on the monotonic CDF.
// The central-mass region is tiny-to-modest, and we only need ~1e-8 accuracy
// for the conformity audit; bisection is robust and avoids the numerical
// pitfalls of the inverse-Beta solver near the tails.
function tInvLeft(p: number, df: number): number {
  if (p === 0.5) return 0;
  // Map to a one-tailed-|t| query: let q be the two-tailed probability.
  // If p < 0.5, the answer is negative; if p > 0.5, positive.
  const leftTail = p < 0.5;
  const q = leftTail ? 2 * p : 2 * (1 - p);
  // tTwoTailed(x, df) is monotonically decreasing in x, from 1 at 0 to 0 at ∞.
  // Bracket the root:
  let lo = 0;
  let hi = 1;
  // Grow hi until tTwoTailed(hi) < q.
  for (let i = 0; i < 60 && tTwoTailed(hi, df) > q; i++) hi *= 2;
  // Bisection.
  for (let i = 0; i < 100; i++) {
    const mid = 0.5 * (lo + hi);
    if (tTwoTailed(mid, df) > q) lo = mid;
    else hi = mid;
    if (hi - lo < 1e-12 * Math.max(1, hi)) break;
  }
  const mag = 0.5 * (lo + hi);
  return leftTail ? -mag : mag;
}

// ---- T.DIST(x, deg_freedom, cumulative) ----
function tDistCompute(
  x: number,
  df: number,
  cumulative: boolean,
): number | SpreadsheetError {
  if (!Number.isFinite(x) || !Number.isFinite(df)) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  if (df < 1) return new SpreadsheetError(ErrorType.NUM);
  const value = cumulative ? tCdf(x, df) : tPdf(x, df);
  if (!Number.isFinite(value)) return new SpreadsheetError(ErrorType.NUM);
  return value;
}

const T_DIST = defineVectorizedFormulaFunction(
  {
    id: "t.dist",
    canonicalName: "T.DIST",
    category: "statistics",
    localizedNames: {
      en: ["T.DIST"],
      fr: ["LOI.STUDENT.N", "T.DIST"],
    },
    parameters: [
      { kind: "strict-approx-number" },
      { kind: "count" },
      { kind: "approx-number" },
    ],
  },
  (args, ctx): CellValue => {
    const x = args[0] as number;
    const df = args[1] as number;
    const cumulative = isCumulativeTrue(args[2]);
    const result = tDistCompute(x, df, cumulative);
    if (result instanceof SpreadsheetError) return result;
    return ctx.numeric.fromNumber(result);
  },
);

// ---- T.DIST.2T(x, deg_freedom) — two-tailed (requires x ≥ 0) ----
const T_DIST_2T = defineVectorizedFormulaFunction(
  {
    id: "t.dist.2t",
    canonicalName: "T.DIST.2T",
    category: "statistics",
    localizedNames: {
      en: ["T.DIST.2T"],
      fr: ["LOI.STUDENT.BILATERALE", "T.DIST.2T"],
    },
    parameters: [
      { kind: "strict-approx-number" },
      { kind: "count" },
    ],
  },
  (args, ctx): CellValue => {
    const x = args[0] as number;
    const df = args[1] as number;
    if (!Number.isFinite(x) || !Number.isFinite(df)) {
      return new SpreadsheetError(ErrorType.NUM);
    }
    if (df < 1) return new SpreadsheetError(ErrorType.NUM);
    if (x < 0) return new SpreadsheetError(ErrorType.NUM);
    return ctx.numeric.fromNumber(tTwoTailed(x, df));
  },
);

// ---- T.DIST.RT(x, deg_freedom) — right-tail ----
const T_DIST_RT = defineVectorizedFormulaFunction(
  {
    id: "t.dist.rt",
    canonicalName: "T.DIST.RT",
    category: "statistics",
    localizedNames: {
      en: ["T.DIST.RT"],
      fr: ["LOI.STUDENT.DROITE", "T.DIST.RT"],
    },
    parameters: [
      { kind: "strict-approx-number" },
      { kind: "count" },
    ],
  },
  (args, ctx): CellValue => {
    const x = args[0] as number;
    const df = args[1] as number;
    if (!Number.isFinite(x) || !Number.isFinite(df)) {
      return new SpreadsheetError(ErrorType.NUM);
    }
    if (df < 1) return new SpreadsheetError(ErrorType.NUM);
    return ctx.numeric.fromNumber(1 - tCdf(x, df));
  },
);

// ---- T.INV(probability, deg_freedom) — inverse left-tail CDF ----
function tInvCompute(
  p: number,
  df: number,
): number | SpreadsheetError {
  if (!Number.isFinite(p) || !Number.isFinite(df)) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  if (df < 1) return new SpreadsheetError(ErrorType.NUM);
  if (p <= 0 || p >= 1) return new SpreadsheetError(ErrorType.NUM);
  return tInvLeft(p, df);
}

const T_INV = defineVectorizedFormulaFunction(
  {
    id: "t.inv",
    canonicalName: "T.INV",
    category: "statistics",
    localizedNames: {
      en: ["T.INV"],
      fr: ["LOI.STUDENT.INVERSE.N", "T.INV"],
    },
    parameters: [
      { kind: "strict-approx-number" },
      { kind: "count" },
    ],
  },
  (args, ctx): CellValue => {
    const p = args[0] as number;
    const df = args[1] as number;
    const result = tInvCompute(p, df);
    if (result instanceof SpreadsheetError) return result;
    return ctx.numeric.fromNumber(result);
  },
);

// ---- T.INV.2T(probability, deg_freedom) — inverse two-tailed ----
function tInv2TCompute(
  p: number,
  df: number,
): number | SpreadsheetError {
  if (!Number.isFinite(p) || !Number.isFinite(df)) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  if (df < 1) return new SpreadsheetError(ErrorType.NUM);
  if (p <= 0 || p > 1) return new SpreadsheetError(ErrorType.NUM);
  // Two-tailed: P(|T| > t) = p  ⇔  left-tail P(T ≤ t) = 1 - p/2 (positive t).
  if (p === 1) return 0;
  return tInvLeft(1 - p / 2, df);
}

const T_INV_2T = defineVectorizedFormulaFunction(
  {
    id: "t.inv.2t",
    canonicalName: "T.INV.2T",
    category: "statistics",
    aliases: ["TINV"],
    localizedNames: {
      en: ["T.INV.2T", "TINV"],
      fr: ["LOI.STUDENT.INVERSE.BILATERALE", "T.INV.2T", "LOI.STUDENT.INVERSE", "TINV"],
    },
    parameters: [
      { kind: "strict-approx-number" },
      { kind: "count" },
    ],
  },
  (args, ctx): CellValue => {
    const p = args[0] as number;
    const df = args[1] as number;
    const result = tInv2TCompute(p, df);
    if (result instanceof SpreadsheetError) return result;
    return ctx.numeric.fromNumber(result);
  },
);

// ---- TDIST(x, deg_freedom, tails) — legacy ----
// tails=1 → right-tail (requires x ≥ 0); tails=2 → two-tailed (requires x ≥ 0).
const TDIST = defineVectorizedFormulaFunction(
  {
    id: "tdist",
    canonicalName: "TDIST",
    category: "statistics",
    localizedNames: {
      en: ["TDIST"],
      fr: ["LOI.STUDENT", "TDIST"],
    },
    parameters: [
      { kind: "strict-approx-number" },
      { kind: "count" },
      { kind: "count" },
    ],
  },
  (args, ctx): CellValue => {
    const x = args[0] as number;
    const df = args[1] as number;
    const tails = args[2] as number;
    if (!Number.isFinite(x) || !Number.isFinite(df)) {
      return new SpreadsheetError(ErrorType.NUM);
    }
    if (df < 1) return new SpreadsheetError(ErrorType.NUM);
    if (x < 0) return new SpreadsheetError(ErrorType.NUM);
    if (tails !== 1 && tails !== 2) return new SpreadsheetError(ErrorType.NUM);
    if (tails === 1) return ctx.numeric.fromNumber(1 - tCdf(x, df));
    return ctx.numeric.fromNumber(tTwoTailed(x, df));
  },
);

// ---- T.TEST / TTEST(array1, array2, tails, type) ----
// type 1 = paired; type 2 = two-sample equal variance; type 3 = two-sample unequal.
function tTestImpl(
  args: ASTNode[],
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): FormulaResult {
  if (args.length !== 4) return new SpreadsheetError(ErrorType.VALUE);

  const aGrid = collectRangeGrid(args[0], ctx, evaluate);
  if (isError(aGrid)) return aGrid;
  const bGrid = collectRangeGrid(args[1], ctx, evaluate);
  if (isError(bGrid)) return bGrid;

  const tailsVal = evaluate(args[2], ctx);
  if (isError(tailsVal)) return tailsVal;
  const tailsNum = coerceToNumeric(tailsVal, ctx.numeric);
  if (isError(tailsNum)) return tailsNum;
  const tails = Math.trunc(ctx.numeric.toApproxNumber(tailsNum));
  if (tails !== 1 && tails !== 2) return new SpreadsheetError(ErrorType.NUM);

  const typeVal = evaluate(args[3], ctx);
  if (isError(typeVal)) return typeVal;
  const typeNum = coerceToNumeric(typeVal, ctx.numeric);
  if (isError(typeNum)) return typeNum;
  const type = Math.trunc(ctx.numeric.toApproxNumber(typeNum));
  if (type !== 1 && type !== 2 && type !== 3) {
    return new SpreadsheetError(ErrorType.NUM);
  }

  if (type === 1) {
    // Paired: require equal counts (walk grids in lock-step).
    if (aGrid.width !== bGrid.width || aGrid.height !== bGrid.height) {
      return new SpreadsheetError(ErrorType.NA);
    }
    const diffs: number[] = [];
    for (let r = 0; r < aGrid.height; r++) {
      for (let c = 0; c < aGrid.width; c++) {
        const ao = aGrid.grid[r]?.[c] ?? null;
        const bo = bGrid.grid[r]?.[c] ?? null;
        if (isError(ao)) return ao;
        if (isError(bo)) return bo;
        const aBlank = ao === null || ao === "" || typeof ao === "string";
        const bBlank = bo === null || bo === "" || typeof bo === "string";
        if (aBlank || bBlank) continue;
        const an = coerceScalarToNumeric(ao, ctx.numeric);
        if (isError(an)) return an;
        const bn = coerceScalarToNumeric(bo, ctx.numeric);
        if (isError(bn)) return bn;
        diffs.push(
          ctx.numeric.toApproxNumber(an) - ctx.numeric.toApproxNumber(bn),
        );
      }
    }
    if (diffs.length < 2) return new SpreadsheetError(ErrorType.NA);
    const n = diffs.length;
    const mean = diffs.reduce((s, v) => s + v, 0) / n;
    const ss = diffs.reduce((s, v) => s + (v - mean) ** 2, 0);
    const variance = ss / (n - 1);
    if (variance === 0) return new SpreadsheetError(ErrorType.DIV0);
    const t = mean / Math.sqrt(variance / n);
    const df = n - 1;
    const p = tails === 1 ? 1 - tCdf(Math.abs(t), df) : tTwoTailed(Math.abs(t), df);
    return ctx.numeric.fromNumber(p);
  }

  const aNums = gridToNumbers(aGrid.grid, ctx);
  if (isError(aNums)) return aNums;
  const bNums = gridToNumbers(bGrid.grid, ctx);
  if (isError(bNums)) return bNums;
  if (aNums.length < 2 || bNums.length < 2) {
    return new SpreadsheetError(ErrorType.NA);
  }
  const n1 = aNums.length;
  const n2 = bNums.length;
  const mean1 = aNums.reduce((s, v) => s + v, 0) / n1;
  const mean2 = bNums.reduce((s, v) => s + v, 0) / n2;
  const ss1 = aNums.reduce((s, v) => s + (v - mean1) ** 2, 0);
  const ss2 = bNums.reduce((s, v) => s + (v - mean2) ** 2, 0);
  const var1 = ss1 / (n1 - 1);
  const var2 = ss2 / (n2 - 1);

  let tStat: number;
  let df: number;
  if (type === 2) {
    // Pooled equal-variance two-sample t.
    const pooled = (ss1 + ss2) / (n1 + n2 - 2);
    if (pooled === 0) return new SpreadsheetError(ErrorType.DIV0);
    tStat = (mean1 - mean2) / Math.sqrt(pooled * (1 / n1 + 1 / n2));
    df = n1 + n2 - 2;
  } else {
    // Welch unequal-variance two-sample t.
    if (var1 === 0 && var2 === 0) return new SpreadsheetError(ErrorType.DIV0);
    const se = Math.sqrt(var1 / n1 + var2 / n2);
    if (se === 0) return new SpreadsheetError(ErrorType.DIV0);
    tStat = (mean1 - mean2) / se;
    const num = (var1 / n1 + var2 / n2) ** 2;
    const den = (var1 / n1) ** 2 / (n1 - 1) + (var2 / n2) ** 2 / (n2 - 1);
    df = num / den;
  }
  if (!Number.isFinite(tStat) || !Number.isFinite(df) || df < 1) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  const p = tails === 1
    ? 1 - tCdf(Math.abs(tStat), df)
    : tTwoTailed(Math.abs(tStat), df);
  return ctx.numeric.fromNumber(p);
}

const T_TEST: FormulaFunctionDefinition = {
  id: "t.test",
  canonicalName: "T.TEST",
  category: "statistics",
  aliases: ["TTEST"],
  localizedNames: {
    en: ["T.TEST", "TTEST"],
    fr: ["T.TEST", "TEST.STUDENT", "TTEST"],
  },
  impl: tTestImpl,
};

// --- Lognormal -------------------------------------------------------------

function lognormDistCompute(
  x: number,
  mean: number,
  sd: number,
  cumulative: boolean,
): number | SpreadsheetError {
  if (
    !Number.isFinite(x) ||
    !Number.isFinite(mean) ||
    !Number.isFinite(sd)
  ) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  if (x <= 0) return new SpreadsheetError(ErrorType.NUM);
  if (sd <= 0) return new SpreadsheetError(ErrorType.NUM);
  const z = (Math.log(x) - mean) / sd;
  if (cumulative) return normCdf(z);
  // PDF: (1/(x·sd·√(2π))) · exp(-(ln(x)-µ)²/(2σ²)) = normPdf(z)/(x·sd)
  return normPdf(z) / (x * sd);
}

const LOGNORM_DIST = defineVectorizedFormulaFunction(
  {
    id: "lognorm.dist",
    canonicalName: "LOGNORM.DIST",
    category: "statistics",
    localizedNames: {
      en: ["LOGNORM.DIST"],
      fr: ["LOI.LOGNORMALE.N", "LOGNORM.DIST"],
    },
    parameters: [
      { kind: "strict-approx-number" },
      { kind: "strict-approx-number" },
      { kind: "strict-approx-number" },
      { kind: "approx-number" },
    ],
  },
  (args, ctx): CellValue => {
    const x = args[0] as number;
    const mean = args[1] as number;
    const sd = args[2] as number;
    const cumulative = isCumulativeTrue(args[3]);
    const result = lognormDistCompute(x, mean, sd, cumulative);
    if (result instanceof SpreadsheetError) return result;
    return ctx.numeric.fromNumber(result);
  },
);

// ---- LOGNORMDIST(x, mean, standard_dev) — legacy CDF-only ----
const LOGNORMDIST = defineVectorizedFormulaFunction(
  {
    id: "lognormdist",
    canonicalName: "LOGNORMDIST",
    category: "statistics",
    localizedNames: {
      en: ["LOGNORMDIST"],
      fr: ["LOI.LOGNORMALE", "LOGNORMDIST"],
    },
    parameters: [
      { kind: "strict-approx-number" },
      { kind: "strict-approx-number" },
      { kind: "strict-approx-number" },
    ],
  },
  (args, ctx): CellValue => {
    const x = args[0] as number;
    const mean = args[1] as number;
    const sd = args[2] as number;
    const result = lognormDistCompute(x, mean, sd, true);
    if (result instanceof SpreadsheetError) return result;
    return ctx.numeric.fromNumber(result);
  },
);

// ---- LOGNORM.INV(probability, mean, standard_dev) ----
function lognormInvCompute(
  p: number,
  mean: number,
  sd: number,
): number | SpreadsheetError {
  if (
    !Number.isFinite(p) ||
    !Number.isFinite(mean) ||
    !Number.isFinite(sd)
  ) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  if (sd <= 0) return new SpreadsheetError(ErrorType.NUM);
  if (p <= 0 || p >= 1) return new SpreadsheetError(ErrorType.NUM);
  const z = normInv(p);
  if (z instanceof SpreadsheetError) return z;
  return Math.exp(mean + sd * z);
}

const LOGNORM_INV = defineVectorizedFormulaFunction(
  {
    id: "lognorm.inv",
    canonicalName: "LOGNORM.INV",
    category: "statistics",
    aliases: ["LOGINV"],
    localizedNames: {
      en: ["LOGNORM.INV", "LOGINV"],
      fr: ["LOI.LOGNORMALE.INVERSE.N", "LOGNORM.INV", "LOI.LOGNORMALE.INVERSE", "LOGINV"],
    },
    parameters: [
      { kind: "strict-approx-number" },
      { kind: "strict-approx-number" },
      { kind: "strict-approx-number" },
    ],
  },
  (args, ctx): CellValue => {
    const p = args[0] as number;
    const mean = args[1] as number;
    const sd = args[2] as number;
    const result = lognormInvCompute(p, mean, sd);
    if (result instanceof SpreadsheetError) return result;
    return ctx.numeric.fromNumber(result);
  },
);

// --- Hypergeometric --------------------------------------------------------

function hypgeomPmf(
  k: number,
  nSample: number,
  kPop: number,
  nPop: number,
): number {
  // C(kPop, k) · C(nPop - kPop, nSample - k) / C(nPop, nSample)
  // Evaluate via logs for numerical stability on large populations.
  const logP =
    lnChoose(kPop, k) +
    lnChoose(nPop - kPop, nSample - k) -
    lnChoose(nPop, nSample);
  return Math.exp(logP);
}

function hypgeomDistCompute(
  sampleS: number,
  numSample: number,
  popS: number,
  numPop: number,
  cumulative: boolean,
): number | SpreadsheetError {
  if (
    !Number.isFinite(sampleS) ||
    !Number.isFinite(numSample) ||
    !Number.isFinite(popS) ||
    !Number.isFinite(numPop)
  ) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  if (sampleS < 0 || numSample < 0 || popS < 0 || numPop < 0) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  if (numSample > numPop) return new SpreadsheetError(ErrorType.NUM);
  if (popS > numPop) return new SpreadsheetError(ErrorType.NUM);
  if (sampleS > numSample) return new SpreadsheetError(ErrorType.NUM);
  if (sampleS > popS) return new SpreadsheetError(ErrorType.NUM);
  // Also require sampleS ≥ max(0, numSample - (numPop - popS)) per Excel.
  const loBound = Math.max(0, numSample - (numPop - popS));
  if (sampleS < loBound) return new SpreadsheetError(ErrorType.NUM);
  if (!cumulative) {
    return hypgeomPmf(sampleS, numSample, popS, numPop);
  }
  let total = 0;
  for (let k = loBound; k <= sampleS; k++) {
    total += hypgeomPmf(k, numSample, popS, numPop);
  }
  return Math.min(1, total);
}

const HYPGEOM_DIST = defineVectorizedFormulaFunction(
  {
    id: "hypgeom.dist",
    canonicalName: "HYPGEOM.DIST",
    category: "statistics",
    localizedNames: {
      en: ["HYPGEOM.DIST"],
      fr: ["LOI.HYPERGEOMETRIQUE.N", "HYPGEOM.DIST"],
    },
    parameters: [
      { kind: "count" },
      { kind: "count" },
      { kind: "count" },
      { kind: "count" },
      { kind: "approx-number" },
    ],
  },
  (args, ctx): CellValue => {
    const sampleS = args[0] as number;
    const numSample = args[1] as number;
    const popS = args[2] as number;
    const numPop = args[3] as number;
    const cumulative = isCumulativeTrue(args[4]);
    const result = hypgeomDistCompute(sampleS, numSample, popS, numPop, cumulative);
    if (result instanceof SpreadsheetError) return result;
    return ctx.numeric.fromNumber(result);
  },
);

// ---- HYPGEOMDIST(sample_s, number_sample, population_s, number_pop) — legacy ----
const HYPGEOMDIST = defineVectorizedFormulaFunction(
  {
    id: "hypgeomdist",
    canonicalName: "HYPGEOMDIST",
    category: "statistics",
    localizedNames: {
      en: ["HYPGEOMDIST"],
      fr: ["LOI.HYPERGEOMETRIQUE", "HYPGEOMDIST"],
    },
    parameters: [
      { kind: "count" },
      { kind: "count" },
      { kind: "count" },
      { kind: "count" },
    ],
  },
  (args, ctx): CellValue => {
    const sampleS = args[0] as number;
    const numSample = args[1] as number;
    const popS = args[2] as number;
    const numPop = args[3] as number;
    const result = hypgeomDistCompute(sampleS, numSample, popS, numPop, false);
    if (result instanceof SpreadsheetError) return result;
    return ctx.numeric.fromNumber(result);
  },
);

// --- Negative binomial -----------------------------------------------------

function negBinomPmf(f: number, s: number, p: number): number {
  // P(X = f) = C(f + s - 1, f) · p^s · (1-p)^f
  if (p === 0) return f === 0 && s === 0 ? 1 : 0;
  if (p === 1) return f === 0 ? 1 : 0;
  const logP =
    lnChoose(f + s - 1, f) + s * Math.log(p) + f * Math.log(1 - p);
  return Math.exp(logP);
}

function negBinomDistCompute(
  f: number,
  s: number,
  p: number,
  cumulative: boolean,
): number | SpreadsheetError {
  if (!Number.isFinite(f) || !Number.isFinite(s) || !Number.isFinite(p)) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  if (f < 0 || s < 1) return new SpreadsheetError(ErrorType.NUM);
  if (p < 0 || p > 1) return new SpreadsheetError(ErrorType.NUM);
  if (!cumulative) return negBinomPmf(f, s, p);
  let total = 0;
  for (let k = 0; k <= f; k++) total += negBinomPmf(k, s, p);
  return Math.min(1, total);
}

const NEGBINOM_DIST = defineVectorizedFormulaFunction(
  {
    id: "negbinom.dist",
    canonicalName: "NEGBINOM.DIST",
    category: "statistics",
    localizedNames: {
      en: ["NEGBINOM.DIST"],
      fr: ["LOI.BINOMIALE.NEG.N", "NEGBINOM.DIST"],
    },
    parameters: [
      { kind: "count" },
      { kind: "count" },
      { kind: "strict-approx-number" },
      { kind: "approx-number" },
    ],
  },
  (args, ctx): CellValue => {
    const f = args[0] as number;
    const s = args[1] as number;
    const p = args[2] as number;
    const cumulative = isCumulativeTrue(args[3]);
    const result = negBinomDistCompute(f, s, p, cumulative);
    if (result instanceof SpreadsheetError) return result;
    return ctx.numeric.fromNumber(result);
  },
);

// ---- NEGBINOMDIST(number_f, number_s, probability_s) — legacy PMF-only ----
const NEGBINOMDIST = defineVectorizedFormulaFunction(
  {
    id: "negbinomdist",
    canonicalName: "NEGBINOMDIST",
    category: "statistics",
    localizedNames: {
      en: ["NEGBINOMDIST"],
      fr: ["LOI.BINOMIALE.NEG", "NEGBINOMDIST"],
    },
    parameters: [
      { kind: "count" },
      { kind: "count" },
      { kind: "strict-approx-number" },
    ],
  },
  (args, ctx): CellValue => {
    const f = args[0] as number;
    const s = args[1] as number;
    const p = args[2] as number;
    const result = negBinomDistCompute(f, s, p, false);
    if (result instanceof SpreadsheetError) return result;
    return ctx.numeric.fromNumber(result);
  },
);

// --- Weibull ---------------------------------------------------------------

function weibullCompute(
  x: number,
  alpha: number,
  beta: number,
  cumulative: boolean,
): number | SpreadsheetError {
  if (
    !Number.isFinite(x) ||
    !Number.isFinite(alpha) ||
    !Number.isFinite(beta)
  ) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  if (x < 0) return new SpreadsheetError(ErrorType.NUM);
  if (alpha <= 0 || beta <= 0) return new SpreadsheetError(ErrorType.NUM);
  const ratio = x / beta;
  if (cumulative) return 1 - Math.exp(-Math.pow(ratio, alpha));
  // PDF = (α/β^α)·x^(α-1)·exp(-(x/β)^α); use ratio form to stay stable.
  return (alpha / beta) * Math.pow(ratio, alpha - 1) * Math.exp(-Math.pow(ratio, alpha));
}

const WEIBULL_DIST = defineVectorizedFormulaFunction(
  {
    id: "weibull.dist",
    canonicalName: "WEIBULL.DIST",
    category: "statistics",
    aliases: ["WEIBULL"],
    localizedNames: {
      en: ["WEIBULL.DIST", "WEIBULL"],
      fr: ["LOI.WEIBULL.N", "WEIBULL.DIST", "LOI.WEIBULL", "WEIBULL"],
    },
    parameters: [
      { kind: "strict-approx-number" },
      { kind: "strict-approx-number" },
      { kind: "strict-approx-number" },
      { kind: "approx-number" },
    ],
  },
  (args, ctx): CellValue => {
    const x = args[0] as number;
    const alpha = args[1] as number;
    const beta = args[2] as number;
    const cumulative = isCumulativeTrue(args[3]);
    const result = weibullCompute(x, alpha, beta, cumulative);
    if (result instanceof SpreadsheetError) return result;
    return ctx.numeric.fromNumber(result);
  },
);

// --- PROB ------------------------------------------------------------------
// PROB(x_range, prob_range, lower_limit, [upper_limit])
// Sum of probabilities for x values where lower ≤ x ≤ upper.
function probImpl(
  args: ASTNode[],
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): FormulaResult {
  if (args.length < 3 || args.length > 4) {
    return new SpreadsheetError(ErrorType.VALUE);
  }

  const xGrid = collectRangeGrid(args[0], ctx, evaluate);
  if (isError(xGrid)) return xGrid;
  const pGrid = collectRangeGrid(args[1], ctx, evaluate);
  if (isError(pGrid)) return pGrid;

  const xCellCount = xGrid.width * xGrid.height;
  const pCellCount = pGrid.width * pGrid.height;
  if (xCellCount !== pCellCount) {
    return new SpreadsheetError(ErrorType.NA);
  }

  // Walk x/probability inputs in lock-step so associated probabilities stay
  // attached to the original x values even when one side contains blanks/text.
  const xNums: number[] = [];
  const pNums: number[] = [];
  for (let i = 0; i < xCellCount; i += 1) {
    const xRow = Math.floor(i / xGrid.width);
    const xCol = i % xGrid.width;
    const pRow = Math.floor(i / pGrid.width);
    const pCol = i % pGrid.width;
    const xCell = xGrid.grid[xRow]?.[xCol] ?? null;
    const pCell = pGrid.grid[pRow]?.[pCol] ?? null;
    if (isError(xCell)) return xCell;
    if (isError(pCell)) return pCell;

    const xBlank = xCell === null || xCell === "" || typeof xCell === "string";
    const pBlank = pCell === null || pCell === "" || typeof pCell === "string";
    if (xBlank || pBlank) continue;

    const xNumeric = coerceScalarToNumeric(xCell, ctx.numeric);
    if (isError(xNumeric)) return xNumeric;
    const pNumeric = coerceScalarToNumeric(pCell, ctx.numeric);
    if (isError(pNumeric)) return pNumeric;
    xNums.push(ctx.numeric.toApproxNumber(xNumeric));
    pNums.push(ctx.numeric.toApproxNumber(pNumeric));
  }

  if (xNums.length === 0) {
    return new SpreadsheetError(ErrorType.NA);
  }

  // Validate probabilities: each in (0, 1], total sum ≈ 1.
  let sum = 0;
  for (const pv of pNums) {
    if (!Number.isFinite(pv)) return new SpreadsheetError(ErrorType.NUM);
    if (pv <= 0 || pv > 1) return new SpreadsheetError(ErrorType.NUM);
    sum += pv;
  }
  if (Math.abs(sum - 1) > 1e-9) return new SpreadsheetError(ErrorType.NUM);

  const lowerVal = evaluate(args[2], ctx);
  if (isError(lowerVal)) return lowerVal;
  const lowerNum = coerceToNumeric(lowerVal, ctx.numeric);
  if (isError(lowerNum)) return lowerNum;
  const lower = ctx.numeric.toApproxNumber(lowerNum);
  if (!Number.isFinite(lower)) return new SpreadsheetError(ErrorType.NUM);

  let upper = lower;
  if (args.length === 4 && args[3] && args[3].type !== "omitted") {
    const upperVal = evaluate(args[3], ctx);
    if (isError(upperVal)) return upperVal;
    const upperNum = coerceToNumeric(upperVal, ctx.numeric);
    if (isError(upperNum)) return upperNum;
    upper = ctx.numeric.toApproxNumber(upperNum);
    if (!Number.isFinite(upper)) return new SpreadsheetError(ErrorType.NUM);
  }

  const lo = Math.min(lower, upper);
  const hi = Math.max(lower, upper);
  let total = 0;
  for (let i = 0; i < xNums.length; i++) {
    const x = xNums[i];
    if (x >= lo && x <= hi) total += pNums[i];
  }
  return ctx.numeric.fromNumber(total);
}

const PROB: FormulaFunctionDefinition = {
  id: "prob",
  canonicalName: "PROB",
  category: "statistics",
  localizedNames: {
    en: ["PROB"],
    fr: ["PROBABILITE", "PROB"],
  },
  impl: probImpl,
};

// -----------------------------------------------------------------------------
// Export
// -----------------------------------------------------------------------------

export const STATISTICS_DISTRIBUTIONS_CORE_FUNCTIONS: FormulaFunctionDefinition[] = [
  BETA_DIST,
  BETA_INV,
  BETADIST,
  BINOM_DIST,
  BINOM_DIST_RANGE,
  BINOM_INV,
  CHISQ_DIST,
  CHISQ_DIST_RT,
  CHISQ_INV,
  CHISQ_INV_RT,
  CHISQ_TEST,
  CONFIDENCE_NORM,
  CONFIDENCE_T,
  EXPON_DIST,
  F_DIST,
  F_DIST_RT,
  F_INV,
  F_INV_RT,
  F_TEST,
  GAMMA,
  GAMMA_DIST,
  GAMMA_INV,
  HYPGEOM_DIST,
  HYPGEOMDIST,
  LOGNORM_DIST,
  LOGNORM_INV,
  LOGNORMDIST,
  NEGBINOM_DIST,
  NEGBINOMDIST,
  NORM_DIST,
  NORM_INV,
  NORM_S_DIST,
  NORM_S_INV,
  NORMSDIST,
  GAUSS,
  PHI,
  POISSON_DIST,
  PROB,
  T_DIST,
  T_DIST_2T,
  T_DIST_RT,
  T_INV,
  T_INV_2T,
  T_TEST,
  TDIST,
  WEIBULL_DIST,
  Z_TEST,
];
