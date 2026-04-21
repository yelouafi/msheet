import type { CellValue } from "../../core/types";
import type {
  FormulaFunctionDefinition,
  FormulaFunctionParameter,
} from "../function-definition";
import { SpreadsheetError, ErrorType } from "../../core/errors";
import {
  defineVectorizedFormulaFunction,
  type VectorizedFormulaFunctionArgument,
} from "../function-runner";

// -----------------------------------------------------------------------------
// Bessel-function numerics
//
// Each of the four Excel Bessel functions (BESSELI, BESSELJ, BESSELK, BESSELY)
// is implemented from scratch using standard series and asymptotic expansions.
// No external dependencies — everything below uses plain JavaScript math, in the
// same spirit as the ERF/GAMMA helpers in `math-special.ts`.
//
// Accuracy target: at least 6 significant digits against Excel reference values
// across the practical domain exercised by the conformity audit.
// -----------------------------------------------------------------------------

const EULER_GAMMA = 0.5772156649015329;

/**
 * Log of factorial via the Lanczos Gamma approximation.
 * Used to keep factorials in the Bessel series numerically stable for moderate n.
 */
function lnFactorial(n: number): number {
  if (n < 2) return 0;
  // Use Lanczos on Gamma(n + 1).
  return gammaln(n + 1);
}

function gammaln(x: number): number {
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

/**
 * Digamma value ψ(m) for positive integer m using the harmonic-number identity
 *   ψ(1) = -γ, ψ(m) = -γ + Σ_{j=1}^{m-1} 1/j
 *
 * Only needed for BESSELY / BESSELK, both of which are called with non-negative
 * integer orders, so a simple harmonic summation is fine.
 */
function digammaInt(m: number): number {
  let sum = -EULER_GAMMA;
  for (let j = 1; j < m; j++) {
    sum += 1 / j;
  }
  return sum;
}

/**
 * Series form of J_n(x) for non-negative integer n:
 *   J_n(x) = Σ_{k≥0} ((-1)^k / (k! (n+k)!)) (x/2)^(n+2k)
 *
 * Converges well for |x| up to ~20. For larger |x| we use backward recurrence
 * (Miller's algorithm) which is numerically stable for J_n and I_n variants.
 */
function besselJSeries(x: number, n: number): number {
  const halfX = x / 2;
  const halfX2 = halfX * halfX;

  // Leading term: (x/2)^n / n!
  // Compute via exp(n·ln(x/2) - lnFactorial(n)) when x/2 != 0 and n > 0.
  let term: number;
  if (n === 0) {
    term = 1;
  } else if (halfX === 0) {
    return 0;
  } else {
    // Use logs to avoid overflow for moderately large n.
    const sign = halfX < 0 ? (n % 2 === 0 ? 1 : -1) : 1;
    const absLead = Math.exp(n * Math.log(Math.abs(halfX)) - lnFactorial(n));
    term = sign * absLead;
  }

  let sum = term;
  for (let k = 1; k < 200; k++) {
    // ratio: term_k / term_{k-1} = -(x/2)^2 / (k * (n + k))
    term *= -halfX2 / (k * (n + k));
    sum += term;
    if (Math.abs(term) < Math.abs(sum) * 1e-17) break;
  }
  return sum;
}

/**
 * Miller's algorithm for J_n(x): stable backward recurrence for moderate x and n.
 * Used when the direct series would need too many terms.
 *
 * We compute J_n(x) by starting the three-term recurrence
 *   J_{m-1}(x) = (2m/x) J_m(x) - J_{m+1}(x)
 * at a high-enough start index M with J_{M+1} = 0, J_M = 1, then normalise using
 *   J_0(x) + 2 (J_2(x) + J_4(x) + …) = 1
 */
function besselJMiller(x: number, n: number): number {
  const absX = Math.abs(x);
  // Choose starting index: n + ceil(sqrt(40·n)) is a common heuristic; bound it.
  const m0 = n + Math.max(20, Math.ceil(Math.sqrt(40 * Math.max(1, n))));
  const m = 2 * Math.floor((m0 + Math.floor(absX)) / 2); // ensure even for normalisation
  // Recurrence storage — renormalise on overflow.
  let jnp1 = 0;
  let jn = 1;
  let result = 0;
  let normSum = 0;
  for (let k = m; k > 0; k--) {
    const jnm1 = (2 * k / absX) * jn - jnp1;
    jnp1 = jn;
    jn = jnm1;
    // Only even indices contribute to the Bessel normalisation sum (J_0 + 2·(J_2+J_4+...)=1).
    if ((k - 1) % 2 === 0) {
      normSum += 2 * jn;
    }
    if (k - 1 === n) {
      result = jn;
    }
    // Re-scale if values grow too large.
    if (Math.abs(jn) > 1e100) {
      jnp1 /= 1e100;
      jn /= 1e100;
      result /= 1e100;
      normSum /= 1e100;
    }
  }
  // After loop jn is J_0. Adjust normSum: currently normSum double-counts J_0.
  normSum -= jn;
  const j0 = jn;
  const normalisation = j0 + normSum;
  const scaled = result / normalisation;

  // J_n(-x) = (-1)^n · J_n(x)
  if (x < 0 && n % 2 !== 0) return -scaled;
  return scaled;
}

function besselJ(x: number, n: number): number {
  if (n === 0 && x === 0) return 1;
  if (n > 0 && x === 0) return 0;
  // Series is fast and accurate for |x| <= ~15; Miller for larger |x|.
  if (Math.abs(x) <= 15 || n >= Math.abs(x)) {
    return besselJSeries(x, n);
  }
  return besselJMiller(x, n);
}

/**
 * Series form of I_n(x) for non-negative integer n:
 *   I_n(x) = Σ_{k≥0} (1 / (k! (n+k)!)) (x/2)^(n+2k)
 *
 * Converges well for |x| up to ~20. For larger |x| an asymptotic expansion is used.
 */
function besselISeries(x: number, n: number): number {
  const halfX = x / 2;
  const halfX2 = halfX * halfX;

  let term: number;
  if (n === 0) {
    term = 1;
  } else if (halfX === 0) {
    return 0;
  } else {
    const sign = halfX < 0 ? (n % 2 === 0 ? 1 : -1) : 1;
    const absLead = Math.exp(n * Math.log(Math.abs(halfX)) - lnFactorial(n));
    term = sign * absLead;
  }

  let sum = term;
  for (let k = 1; k < 200; k++) {
    term *= halfX2 / (k * (n + k));
    sum += term;
    if (Math.abs(term) < Math.abs(sum) * 1e-17) break;
  }
  return sum;
}

/**
 * Asymptotic expansion of I_n(x) for large x > 0:
 *   I_n(x) ~ (e^x / sqrt(2πx)) · Σ_{k≥0} (-1)^k · a_k(n) / x^k
 *   where a_0 = 1 and a_k(n) = a_{k-1}(n) · (4n² - (2k-1)²) / (8k)
 */
function besselIAsymptotic(x: number, n: number): number {
  const absX = Math.abs(x);
  let term = 1;
  let sum = 1;
  const fourNSq = 4 * n * n;
  for (let k = 1; k < 50; k++) {
    const next = term * -(fourNSq - (2 * k - 1) * (2 * k - 1)) / (8 * k * absX);
    if (k > 1 && Math.abs(next) > Math.abs(term)) break; // diverging
    term = next;
    sum += term;
    if (Math.abs(term) < Math.abs(sum) * 1e-16) break;
  }
  const prefactor = Math.exp(absX) / Math.sqrt(2 * Math.PI * absX);
  const valAbs = prefactor * sum;

  // I_n(-x) = (-1)^n · I_n(x)
  if (x < 0 && n % 2 !== 0) return -valAbs;
  return valAbs;
}

function besselI(x: number, n: number): number {
  if (n === 0 && x === 0) return 1;
  if (n > 0 && x === 0) return 0;
  // Use the series for moderate arguments; asymptotic only for large |x|.
  if (Math.abs(x) <= 20) {
    return besselISeries(x, n);
  }
  return besselIAsymptotic(x, n);
}

/**
 * Y_n(x) for integer order n ≥ 0 and x > 0 via the Abramowitz & Stegun series:
 *
 *   Y_n(x) = (2/π) J_n(x) ln(x/2)
 *          − (1/π) Σ_{k=0}^{n-1} ((n-k-1)!/k!) · (x/2)^(-n+2k)
 *          − (1/π) Σ_{k≥0} ((-1)^k · (ψ(k+1)+ψ(n+k+1)) / (k! (n+k)!)) · (x/2)^(n+2k)
 */
function besselY(x: number, n: number): number {
  const halfX = x / 2;
  const halfX2 = halfX * halfX;
  const ln = Math.log(halfX);

  // First term: (2/π) J_n(x) · ln(x/2)
  const firstTerm = (2 / Math.PI) * besselJ(x, n) * ln;

  // Finite sum (only present when n ≥ 1):
  //   (1/π) Σ_{k=0}^{n-1} (n-k-1)!/k! · (x/2)^(-n+2k)
  let finiteSum = 0;
  if (n >= 1) {
    // Compute the k=0 leading term via logs to avoid overflow for larger n.
    // term_0 = (n-1)! · (x/2)^(-n)
    let term = Math.exp(lnFactorial(n - 1) + (-n) * Math.log(halfX));
    finiteSum = term;
    for (let k = 1; k < n; k++) {
      // ratio: term_k / term_{k-1} = (x/2)^2 · k / ((n-k)·(something))
      // (n-k-1)! / k!  divided by  (n-k)! / (k-1)!  = (k)! / (n-k)! · (n-k-1)! / (k-1)!
      //   = (1 / (n-k)) · (1 / k)
      // And (x/2)^(-n+2k) / (x/2)^(-n+2(k-1)) = (x/2)^2
      term *= halfX2 / (k * (n - k));
      finiteSum += term;
    }
  }
  const secondTerm = -(1 / Math.PI) * finiteSum;

  // Infinite sum:
  //   (1/π) Σ_{k≥0} ((-1)^k · (ψ(k+1)+ψ(n+k+1)) / (k! (n+k)!)) · (x/2)^(n+2k)
  // Compute iteratively. Leading factor a_0 = (x/2)^n / n! · (ψ(1)+ψ(n+1))
  let coef: number;
  if (n === 0) {
    coef = 1;
  } else {
    coef = Math.exp(n * Math.log(halfX) - lnFactorial(n));
  }
  let psiSum = digammaInt(1) + digammaInt(n + 1);
  let infSum = coef * psiSum;
  let sign = 1;
  let termBase = coef; // represents (x/2)^(n+2k) / (k! (n+k)!) without the (-1)^k factor.
  let psiK = digammaInt(1);
  let psiNK = digammaInt(n + 1);
  for (let k = 1; k < 200; k++) {
    // Advance termBase: multiply by (x/2)^2 / (k (n+k))
    termBase *= halfX2 / (k * (n + k));
    psiK += 1 / k;
    psiNK += 1 / (n + k);
    psiSum = psiK + psiNK;
    sign = -sign;
    const contribution = sign * termBase * psiSum;
    infSum += contribution;
    if (Math.abs(contribution) < Math.abs(infSum) * 1e-17) break;
  }
  const thirdTerm = -(1 / Math.PI) * infSum;

  return firstTerm + secondTerm + thirdTerm;
}

/**
 * K_n(x) for integer order n ≥ 0 and x > 0 via Abramowitz & Stegun (9.6.11):
 *
 *   K_n(x) = (1/2)(x/2)^(-n) Σ_{k=0}^{n-1} ((n-k-1)!/k!) · (-x²/4)^k
 *          + (-1)^(n+1) ln(x/2) · I_n(x)
 *          + (-1)^n · (1/2) · (x/2)^n Σ_{k≥0} (ψ(k+1)+ψ(n+k+1)) / (k! (n+k)!) · (x²/4)^k
 */
function besselK(x: number, n: number): number {
  const halfX = x / 2;
  const halfX2 = halfX * halfX;
  const ln = Math.log(halfX);

  // Finite sum (only present when n ≥ 1):
  //   (1/2)(x/2)^(-n) Σ_{k=0}^{n-1} (n-k-1)!/k! · (-x²/4)^k
  let finiteSum = 0;
  if (n >= 1) {
    // Leading term (k = 0): (n-1)! · 1
    let term = Math.exp(lnFactorial(n - 1));
    finiteSum = term;
    for (let k = 1; k < n; k++) {
      // ratio: term_k / term_{k-1} = -(x²/4) / (k · (n-k))
      term *= -halfX2 / (k * (n - k));
      finiteSum += term;
    }
  }
  const firstTerm = 0.5 * Math.exp(-n * Math.log(halfX)) * finiteSum;

  // Second term: (-1)^(n+1) · ln(x/2) · I_n(x)
  const iN = besselI(x, n);
  const signLog = (n + 1) % 2 === 0 ? 1 : -1;
  const secondTerm = signLog * ln * iN;

  // Third term: (-1)^n · (1/2) · (x/2)^n · Σ_{k≥0} (ψ(k+1)+ψ(n+k+1)) / (k! (n+k)!) · (x²/4)^k
  let coef: number;
  if (n === 0) {
    coef = 1;
  } else {
    coef = Math.exp(n * Math.log(halfX) - lnFactorial(n));
  }
  let termBase = coef;
  let psiK = digammaInt(1);
  let psiNK = digammaInt(n + 1);
  let infSum = termBase * (psiK + psiNK);
  for (let k = 1; k < 200; k++) {
    termBase *= halfX2 / (k * (n + k));
    psiK += 1 / k;
    psiNK += 1 / (n + k);
    const contribution = termBase * (psiK + psiNK);
    infSum += contribution;
    if (Math.abs(contribution) < Math.abs(infSum) * 1e-17) break;
  }
  const signPow = n % 2 === 0 ? 1 : -1;
  const thirdTerm = signPow * 0.5 * infSum;

  return firstTerm + secondTerm + thirdTerm;
}

// -----------------------------------------------------------------------------
// Registration helpers
// -----------------------------------------------------------------------------

type BesselFunctionBase = Omit<FormulaFunctionDefinition, "impl" | "parameters">;
type BesselCompute = (x: number, n: number) => number;

/**
 * BESSELI / BESSELJ accept all real x. BESSELK / BESSELY require x > 0.
 */
interface BesselDomainRules {
  requirePositiveX: boolean;
}

const TWO_STRICT_APPROX_PARAMETERS: readonly FormulaFunctionParameter[] = [
  { kind: "strict-approx-number" },
  { kind: "strict-approx-number" },
];

function defineBesselFunction(
  base: BesselFunctionBase,
  rules: BesselDomainRules,
  compute: BesselCompute,
): FormulaFunctionDefinition {
  return defineVectorizedFormulaFunction(
    {
      ...base,
      parameters: TWO_STRICT_APPROX_PARAMETERS,
    },
    (args: readonly VectorizedFormulaFunctionArgument[], ctx): CellValue => {
      const xRaw = args[0] as number;
      const nRaw = args[1] as number;
      if (!Number.isFinite(xRaw) || !Number.isFinite(nRaw)) {
        return new SpreadsheetError(ErrorType.NUM);
      }
      // Excel truncates the order toward zero ("BESSELJ(2, 1.7)" uses order 1).
      const n = Math.trunc(nRaw);
      if (n < 0) {
        return new SpreadsheetError(ErrorType.NUM);
      }
      if (rules.requirePositiveX && xRaw <= 0) {
        return new SpreadsheetError(ErrorType.NUM);
      }
      const result = compute(xRaw, n);
      if (!Number.isFinite(result)) {
        return new SpreadsheetError(ErrorType.NUM);
      }
      return ctx.numeric.fromNumber(result);
    },
  );
}

// -----------------------------------------------------------------------------
// Function definitions
// -----------------------------------------------------------------------------

export const ENGINEERING_BESSEL_FUNCTIONS: FormulaFunctionDefinition[] = [
  defineBesselFunction(
    {
      id: "besseli",
      canonicalName: "BESSELI",
      category: "engineering",
      localizedNames: {
        en: ["BESSELI"],
        fr: ["BESSELI"],
      },
    },
    { requirePositiveX: false },
    (x, n) => besselI(x, n),
  ),
  defineBesselFunction(
    {
      id: "besselj",
      canonicalName: "BESSELJ",
      category: "engineering",
      localizedNames: {
        en: ["BESSELJ"],
        fr: ["BESSELJ"],
      },
    },
    { requirePositiveX: false },
    (x, n) => besselJ(x, n),
  ),
  defineBesselFunction(
    {
      id: "besselk",
      canonicalName: "BESSELK",
      category: "engineering",
      localizedNames: {
        en: ["BESSELK"],
        fr: ["BESSELK"],
      },
    },
    { requirePositiveX: true },
    (x, n) => besselK(x, n),
  ),
  defineBesselFunction(
    {
      id: "bessely",
      canonicalName: "BESSELY",
      category: "engineering",
      localizedNames: {
        en: ["BESSELY"],
        fr: ["BESSELY"],
      },
    },
    { requirePositiveX: true },
    (x, n) => besselY(x, n),
  ),
];
