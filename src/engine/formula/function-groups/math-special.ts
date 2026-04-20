import type { FormulaFunctionDefinition } from "../function-definition";
import { SpreadsheetError, ErrorType, isError } from "../../core/errors";
import { liftBinary, liftUnary } from "../array-lifting";
import { coerceToNumeric } from "../coercion";
import type { FormulaResult } from "../reference-value";

// ── Math helpers ──────────────────────────────────────────────────────────────

/**
 * High-precision error function.
 *
 * For |x| <= 3.5 uses the Taylor series:
 *   erf(x) = (2/√π) Σ_{n=0}^∞ (-1)^n x^(2n+1) / (n! (2n+1))
 *
 * For |x| > 3.5 uses the asymptotic expansion of erfc and subtracts from 1.
 */
function erf(x: number): number {
  if (x === 0) return 0;
  const sign = x < 0 ? -1 : 1;
  const ax = Math.abs(x);

  if (ax <= 3.5) {
    const sqrtPiInv = 2 / Math.sqrt(Math.PI);
    let sum = 0;
    let term = ax;
    const xSq = ax * ax;
    for (let n = 0; n < 50; n++) {
      sum += term;
      const nextTerm = term * -xSq * (2 * n + 1) / ((n + 1) * (2 * n + 3));
      if (Math.abs(nextTerm) < Math.abs(sum) * 1e-16) break;
      term = nextTerm;
    }
    return sign * sqrtPiInv * sum;
  }

  // Large |x|: compute erfc via asymptotic expansion, then erf = 1 - erfc.
  const expXSq = Math.exp(-ax * ax);
  const sqrtPi = Math.sqrt(Math.PI);
  let sum = 1;
  let term = 1;
  for (let n = 1; n <= 30; n++) {
    const nextTerm = term * -(2 * n - 1) / (2 * ax * ax);
    if (Math.abs(nextTerm) >= Math.abs(sum) * 1e-16) break; // diverging or negligible
    if (Math.abs(nextTerm) > Math.abs(term)) break;
    term = nextTerm;
    sum += term;
  }
  const erfcVal = (expXSq / (ax * sqrtPi)) * sum;
  return sign * (1 - erfcVal);
}

/**
 * Complementary error function: erfc(x) = 1 - erf(x).
 */
function erfc(x: number): number {
  return 1 - erf(x);
}

/**
 * Natural log of the Gamma function using the Lanczos approximation (g=7, n=9).
 * Returns NaN for x <= 0 (caller converts to #NUM!).
 */
function gammaln(x: number): number {
  if (x <= 0) return NaN;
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
  const t = x + 7 + 0.5; // g + n - 0.5
  for (let i = 1; i < 9; i++) {
    a += p[i] / (x + i);
  }
  return 0.5 * Math.log(2 * Math.PI) + (x + 0.5) * Math.log(t) - t + Math.log(a);
}

// ── Shared arg helpers ────────────────────────────────────────────────────────

type ImplArgs = Parameters<FormulaFunctionDefinition["impl"]>;
type EvalCtx = ImplArgs[1];

function getApproxValue(
  value: FormulaResult,
  ctx: EvalCtx,
): number | SpreadsheetError {
  if (isError(value)) return value;
  const numeric = coerceToNumeric(value, ctx.numeric);
  if (isError(numeric)) return numeric;
  return ctx.numeric.toApproxNumber(numeric);
}

// ── Function definitions ──────────────────────────────────────────────────────

export const MATH_SPECIAL_FUNCTIONS: FormulaFunctionDefinition[] = [
  // ERF -----------------------------------------------------------------------
  {
    id: "erf",
    canonicalName: "ERF",
    category: "math",
    localizedNames: { en: ["ERF"], fr: ["ERF"] },
    impl: (args, ctx, evaluate) => {
      if (args.length < 1 || args.length > 2) {
        return new SpreadsheetError(ErrorType.VALUE);
      }
      const lowerValue = evaluate(args[0], ctx);

      if (args.length === 1) {
        return liftUnary(lowerValue, (cell) => {
          const lower = getApproxValue(cell, ctx);
          if (isError(lower)) return lower;
          return ctx.numeric.fromNumber(erf(lower));
        });
      }

      const upperValue = evaluate(args[1], ctx);
      return liftBinary(lowerValue, upperValue, (lowerCell, upperCell) => {
        const lower = getApproxValue(lowerCell, ctx);
        if (isError(lower)) return lower;
        const upper = getApproxValue(upperCell, ctx);
        if (isError(upper)) return upper;
        return ctx.numeric.fromNumber(erf(upper) - erf(lower));
      });
    },
  },

  // ERF.PRECISE ---------------------------------------------------------------
  {
    id: "erf.precise",
    canonicalName: "ERF.PRECISE",
    category: "math",
    localizedNames: { en: ["ERF.PRECISE"], fr: ["ERF.PRECISE"] },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = evaluate(args[0], ctx);
      return liftUnary(value, (cell) => {
        const x = getApproxValue(cell, ctx);
        if (isError(x)) return x;
        return ctx.numeric.fromNumber(erf(x));
      });
    },
  },

  // ERFC ----------------------------------------------------------------------
  {
    id: "erfc",
    canonicalName: "ERFC",
    category: "math",
    localizedNames: { en: ["ERFC"], fr: ["ERFC"] },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = evaluate(args[0], ctx);
      return liftUnary(value, (cell) => {
        const x = getApproxValue(cell, ctx);
        if (isError(x)) return x;
        return ctx.numeric.fromNumber(erfc(x));
      });
    },
  },

  // ERFC.PRECISE --------------------------------------------------------------
  {
    id: "erfc.precise",
    canonicalName: "ERFC.PRECISE",
    category: "math",
    localizedNames: { en: ["ERFC.PRECISE"], fr: ["ERFC.PRECISE"] },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = evaluate(args[0], ctx);
      return liftUnary(value, (cell) => {
        const x = getApproxValue(cell, ctx);
        if (isError(x)) return x;
        return ctx.numeric.fromNumber(erfc(x));
      });
    },
  },

  // GAMMALN -------------------------------------------------------------------
  {
    id: "gammaln",
    canonicalName: "GAMMALN",
    category: "math",
    localizedNames: { en: ["GAMMALN"], fr: ["LOI.GAMMA.LN"] },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = evaluate(args[0], ctx);
      return liftUnary(value, (cell) => {
        const x = getApproxValue(cell, ctx);
        if (isError(x)) return x;
        const result = gammaln(x);
        if (!Number.isFinite(result)) return new SpreadsheetError(ErrorType.NUM);
        return ctx.numeric.fromNumber(result);
      });
    },
  },

  // GAMMALN.PRECISE -----------------------------------------------------------
  {
    id: "gammaln.precise",
    canonicalName: "GAMMALN.PRECISE",
    category: "math",
    localizedNames: { en: ["GAMMALN.PRECISE"], fr: ["GAMMALN.PRECISE"] },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const value = evaluate(args[0], ctx);
      return liftUnary(value, (cell) => {
        const x = getApproxValue(cell, ctx);
        if (isError(x)) return x;
        const result = gammaln(x);
        if (!Number.isFinite(result)) return new SpreadsheetError(ErrorType.NUM);
        return ctx.numeric.fromNumber(result);
      });
    },
  },
];
