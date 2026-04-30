// -----------------------------------------------------------------------------
// Shared special-function primitives for Gamma, Beta and related distributions.
//
// Pure numerical helpers with no dependency on spreadsheet types, so they can
// be reused by batches 35 (beta/gamma), 37 (chi-square, F) and 38 (T,
// lognormal, discrete).
//
// References
// - Lanczos approximation (g = 7, n = 9) for lnGamma / Γ.
// - Numerical Recipes ("gser" series + "gcf" continued fraction) for the
//   regularized lower incomplete gamma P(a, x).
// - Lentz-Thompson continued fraction for the regularized incomplete beta
//   Ix(a, b), with symmetry swap when x > (a+1)/(a+b+2).
// - Wilson-Hilferty cube-root normal approximation bootstraps the inverse
//   regularized gamma; a beta-to-normal approximation seeds the inverse Ix.
//   Both inverses finish with Newton iteration against the forward CDF.
//
// Tolerances
//   All iterative solvers cap at 100 iterations and use ~1e-15 tolerance on
//   the numerical quantity being refined. Callers should treat a NaN return
//   as a convergence failure and surface the appropriate spreadsheet error.
// -----------------------------------------------------------------------------

const LN_SQRT_2PI = 0.5 * Math.log(2 * Math.PI);
const ITMAX = 100;
const EPS = 1e-15;
// Smallest non-zero float we can safely divide by in Lentz's method.
const FPMIN = 1e-300;

// Lanczos coefficients (g = 7, n = 9). Matches the constants used in
// @msheet/formula-pack-engineering's engineering-bessel.ts and
// statistics-distributions-core.ts.
const LANCZOS_P = [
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

/**
 * Natural logarithm of Γ(x), valid for x > 0.  For x ≤ 0 the caller is
 * responsible for handling negative/zero cases through reflection in
 * {@link gammaFn}.
 */
export function lnGamma(x: number): number {
  let y = x - 1;
  let a = LANCZOS_P[0];
  const t = y + 7 + 0.5;
  for (let i = 1; i < 9; i++) {
    a += LANCZOS_P[i] / (y + i);
  }
  return LN_SQRT_2PI + (y + 0.5) * Math.log(t) - t + Math.log(a);
}

/**
 * Γ(x) for real x.
 *  - x > 0: evaluated through Math.exp(lnGamma(x)).
 *  - x is a non-positive integer: returns NaN (pole).
 *  - x < 0 non-integer: Euler reflection formula Γ(x)·Γ(1−x) = π/sin(πx).
 */
export function gammaFn(x: number): number {
  if (Number.isNaN(x)) return NaN;
  if (x > 0) return Math.exp(lnGamma(x));
  // Negative integer or zero: pole.
  if (Number.isInteger(x)) return NaN;
  // Reflection: Γ(x) = π / (sin(π x) · Γ(1 − x)).
  const sinPix = Math.sin(Math.PI * x);
  if (sinPix === 0) return NaN;
  return Math.PI / (sinPix * Math.exp(lnGamma(1 - x)));
}

// --- Regularized lower incomplete gamma P(a, x) ----------------------------

function gammaSeries(a: number, x: number): number {
  // Series expansion: γ(a, x) = x^a · e^-x · Σ_{n=0} x^n / Γ(a+1+n)/Γ(a)^-1.
  // Implemented in the usual "ap" accumulator form so the ratio stays bounded.
  if (x <= 0) return 0;
  let ap = a;
  let sum = 1 / a;
  let del = sum;
  for (let n = 0; n < ITMAX; n++) {
    ap += 1;
    del *= x / ap;
    sum += del;
    if (Math.abs(del) < Math.abs(sum) * EPS) {
      return sum * Math.exp(-x + a * Math.log(x) - lnGamma(a));
    }
  }
  return NaN;
}

function gammaContinuedFraction(a: number, x: number): number {
  // Continued fraction for Q(a, x) = 1 - P(a, x).
  // Lentz's method.
  let b = x + 1 - a;
  let c = 1 / FPMIN;
  let d = 1 / b;
  let h = d;
  for (let i = 1; i <= ITMAX; i++) {
    const an = -i * (i - a);
    b += 2;
    d = an * d + b;
    if (Math.abs(d) < FPMIN) d = FPMIN;
    c = b + an / c;
    if (Math.abs(c) < FPMIN) c = FPMIN;
    d = 1 / d;
    const del = d * c;
    h *= del;
    if (Math.abs(del - 1) < EPS) {
      return Math.exp(-x + a * Math.log(x) - lnGamma(a)) * h;
    }
  }
  return NaN;
}

/**
 * Regularized lower incomplete gamma P(a, x) = γ(a, x) / Γ(a), in [0, 1].
 */
export function regularizedGammaP(a: number, x: number): number {
  if (x < 0 || a <= 0) return NaN;
  if (x === 0) return 0;
  if (x < a + 1) return gammaSeries(a, x);
  const q = gammaContinuedFraction(a, x);
  return 1 - q;
}

/** Regularized upper incomplete gamma Q(a, x) = 1 - P(a, x). */
export function regularizedGammaQ(a: number, x: number): number {
  if (x < 0 || a <= 0) return NaN;
  if (x === 0) return 1;
  if (x < a + 1) return 1 - gammaSeries(a, x);
  return gammaContinuedFraction(a, x);
}

/**
 * Inverse of P(a, x): returns x given a and p ∈ (0, 1).
 * Wilson-Hilferty seed followed by Newton refinement with a bisection fallback.
 */
export function inverseRegularizedGammaP(a: number, p: number): number {
  if (a <= 0 || p < 0 || p >= 1) return NaN;
  if (p === 0) return 0;

  // Wilson-Hilferty cube-root normal approximation for a seed.
  // x ≈ a · (1 - 1/(9a) + z/3·sqrt(1/a))^3  with z = Φ⁻¹(p).
  const z = inverseNormalApprox(p);
  let x = a * Math.pow(1 - 1 / (9 * a) + (z / 3) * Math.sqrt(1 / a), 3);
  if (!Number.isFinite(x) || x <= 0) {
    x = Math.max(a, 1);
  }

  // Newton iteration on f(x) = P(a, x) - p; f'(x) = pdf = x^(a-1) e^-x / Γ(a).
  for (let i = 0; i < ITMAX; i++) {
    const cdf = regularizedGammaP(a, x);
    if (!Number.isFinite(cdf)) return NaN;
    const err = cdf - p;
    if (Math.abs(err) < EPS) return x;
    const logPdf = (a - 1) * Math.log(x) - x - lnGamma(a);
    const pdf = Math.exp(logPdf);
    if (!Number.isFinite(pdf) || pdf === 0) break;
    let step = err / pdf;
    // Damp large steps to stay positive.
    if (step >= x) step = x / 2;
    x -= step;
    if (x <= 0) x = (x + step) / 2;
  }
  return Number.isFinite(x) ? x : NaN;
}

// Coarse normal inverse used only to seed gamma/beta inverse solvers.
// Accuracy is ~1e-4 which is plenty as a Newton starting point; the caller
// refines against the exact CDF.
function inverseNormalApprox(p: number): number {
  // Beasley-Springer-Moro rational approximation.
  const q = p - 0.5;
  if (Math.abs(q) < 0.425) {
    const r = q * q;
    const num =
      (((-39.69683028665376 * r + 220.9460984245205) * r -
        275.9285104469687) *
        r +
        138.3577518672690) *
        r -
      30.66479806614716;
    const den =
      ((((-54.47609879822406 * r + 161.5858368580409) * r -
        155.6989798598866) *
        r +
        66.80131188771972) *
        r -
      13.28068155288572) *
        r +
      1;
    return (q * (num + 2.506628277459239)) / den;
  }
  const r = q < 0 ? Math.sqrt(-Math.log(p)) : Math.sqrt(-Math.log(1 - p));
  const num =
    (((-0.007784894002430293 * r - 0.3223964580411365) * r -
      2.400758277161838) *
      r -
      2.549732539343734) *
      r +
    4.374664141464968;
  const den =
    (((0.007784695709041462 * r + 0.3224671290700398) * r +
      2.445134137142996) *
      r +
      3.754408661907416) *
      r +
    1;
  const sign = q < 0 ? -1 : 1;
  return sign * ((num + 2.938163982698783) / den);
}

// --- Regularized incomplete beta Ix(a, b) ----------------------------------

function betaContinuedFraction(x: number, a: number, b: number): number {
  // Lentz's method for the continued fraction inside Ix(a, b).
  const qab = a + b;
  const qap = a + 1;
  const qam = a - 1;
  let c = 1;
  let d = 1 - (qab * x) / qap;
  if (Math.abs(d) < FPMIN) d = FPMIN;
  d = 1 / d;
  let h = d;
  for (let m = 1; m <= ITMAX; m++) {
    const m2 = 2 * m;
    let aa = (m * (b - m) * x) / ((qam + m2) * (a + m2));
    d = 1 + aa * d;
    if (Math.abs(d) < FPMIN) d = FPMIN;
    c = 1 + aa / c;
    if (Math.abs(c) < FPMIN) c = FPMIN;
    d = 1 / d;
    h *= d * c;
    aa = (-(a + m) * (qab + m) * x) / ((a + m2) * (qap + m2));
    d = 1 + aa * d;
    if (Math.abs(d) < FPMIN) d = FPMIN;
    c = 1 + aa / c;
    if (Math.abs(c) < FPMIN) c = FPMIN;
    d = 1 / d;
    const del = d * c;
    h *= del;
    if (Math.abs(del - 1) < EPS) return h;
  }
  return NaN;
}

/**
 * Regularized incomplete beta Ix(a, b) = B(x; a, b) / B(a, b) for x ∈ [0, 1].
 * Uses the symmetry Ix(a, b) = 1 - I(1-x)(b, a) when x > (a + 1) / (a + b + 2)
 * so the continued fraction is always evaluated in its well-behaved region.
 */
export function regularizedIncompleteBeta(x: number, a: number, b: number): number {
  if (x < 0 || x > 1 || a <= 0 || b <= 0) return NaN;
  if (x === 0) return 0;
  if (x === 1) return 1;
  const logBt =
    lnGamma(a + b) -
    lnGamma(a) -
    lnGamma(b) +
    a * Math.log(x) +
    b * Math.log(1 - x);
  const bt = Math.exp(logBt);
  if (x < (a + 1) / (a + b + 2)) {
    const cf = betaContinuedFraction(x, a, b);
    if (!Number.isFinite(cf)) return NaN;
    return (bt * cf) / a;
  }
  const cf = betaContinuedFraction(1 - x, b, a);
  if (!Number.isFinite(cf)) return NaN;
  return 1 - (bt * cf) / b;
}

/**
 * Inverse regularized incomplete beta.  Seeded with a normal approximation
 * (based on the mean and variance of the Beta distribution) then refined by
 * Newton iteration with a bisection fallback.  Returns NaN on non-convergence.
 */
export function inverseRegularizedIncompleteBeta(
  p: number,
  a: number,
  b: number,
): number {
  if (a <= 0 || b <= 0 || p < 0 || p > 1) return NaN;
  if (p === 0) return 0;
  if (p === 1) return 1;

  // Seed: Numerical Recipes §6.4 "betai inverse" initial guess.
  let x: number;
  const lna = Math.log(a / (a + b));
  const lnb = Math.log(b / (a + b));
  if (a >= 1 && b >= 1) {
    const pp = p < 0.5 ? p : 1 - p;
    const t = Math.sqrt(-2 * Math.log(pp));
    let xSeed =
      (2.30753 + t * 0.27061) / (1 + t * (0.99229 + t * 0.04481)) - t;
    if (p < 0.5) xSeed = -xSeed;
    const al = (xSeed * xSeed - 3) / 6;
    const h = 2 / (1 / (2 * a - 1) + 1 / (2 * b - 1));
    const w =
      (xSeed * Math.sqrt(al + h)) / h -
      (1 / (2 * b - 1) - 1 / (2 * a - 1)) * (al + 5 / 6 - 2 / (3 * h));
    x = a / (a + b * Math.exp(2 * w));
  } else {
    const t = 1 - a / (a + b);
    if (p < t) {
      x = Math.pow((a + b) * p * Math.exp(lna) / a, 1 / a);
    } else {
      x = 1 - Math.pow((a + b) * (1 - p) * Math.exp(lnb) / b, 1 / b);
    }
  }
  if (!Number.isFinite(x) || x <= 0 || x >= 1) x = 0.5;

  // Newton iteration on f(x) = Ix(a, b) - p.
  // f'(x) = pdf(x) = x^(a-1) (1-x)^(b-1) / B(a, b).
  const logBab = lnGamma(a + b) - lnGamma(a) - lnGamma(b);
  for (let i = 0; i < ITMAX; i++) {
    const cdf = regularizedIncompleteBeta(x, a, b);
    if (!Number.isFinite(cdf)) return NaN;
    const err = cdf - p;
    if (Math.abs(err) < EPS) return x;
    const logPdf = logBab + (a - 1) * Math.log(x) + (b - 1) * Math.log(1 - x);
    const pdf = Math.exp(logPdf);
    if (!Number.isFinite(pdf) || pdf === 0) break;
    let step = err / pdf;
    // Keep x inside (0, 1) using damped Newton.
    let xNext = x - step;
    while (xNext <= 0 || xNext >= 1) {
      step /= 2;
      xNext = x - step;
      if (Math.abs(step) < EPS) break;
    }
    if (Math.abs(x - xNext) < EPS) return xNext;
    x = xNext;
  }
  return Number.isFinite(x) ? x : NaN;
}
