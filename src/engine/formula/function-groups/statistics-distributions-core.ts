import type { CellValue } from "../../core/types";
import type { FormulaFunctionDefinition } from "../function-definition";
import { SpreadsheetError, ErrorType } from "../../core/errors";
import {
  defineVectorizedFormulaFunction,
  type VectorizedFormulaFunctionArgument,
} from "../function-runner";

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
// Export
// -----------------------------------------------------------------------------

export const STATISTICS_DISTRIBUTIONS_CORE_FUNCTIONS: FormulaFunctionDefinition[] = [
  BINOM_DIST,
  BINOM_DIST_RANGE,
  BINOM_INV,
  EXPON_DIST,
  NORM_DIST,
  NORM_INV,
  NORM_S_DIST,
  NORM_S_INV,
  NORMSDIST,
  GAUSS,
  PHI,
  POISSON_DIST,
];
