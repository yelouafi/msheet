import type { CellValue } from "../../core/types";
import type {
  FormulaFunctionDefinition,
  FormulaFunctionParameter,
} from "../function-definition";
import { SpreadsheetError, ErrorType } from "../../core/errors";
import {
  createVectorizedFunctionImplementation,
  type VectorizedFormulaFunctionArgument,
} from "../function-runner";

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

type MathSpecialEvalContext = Parameters<FormulaFunctionDefinition["impl"]>[1];
type MathSpecialFunctionBase = Omit<FormulaFunctionDefinition, "impl" | "parameters">;

function defineVectorizedMathSpecialFunction(
  definition: MathSpecialFunctionBase & {
    parameters?: readonly FormulaFunctionParameter[];
  },
  implementation: (
    args: readonly VectorizedFormulaFunctionArgument[],
    ctx: MathSpecialEvalContext,
  ) => CellValue,
): FormulaFunctionDefinition {
  const { parameters = [], ...baseDefinition } = definition;
  return {
    ...baseDefinition,
    parameters,
    impl: createVectorizedFunctionImplementation({
      parameters,
      implementation: (args, ctx) => implementation(args, ctx as MathSpecialEvalContext),
    }),
  };
}

function defineUnaryApproxMathSpecialFunction(
  definition: MathSpecialFunctionBase,
  implementation: (value: number, ctx: MathSpecialEvalContext) => CellValue,
): FormulaFunctionDefinition {
  return defineVectorizedMathSpecialFunction(
    {
      ...definition,
      parameters: [{ kind: "approx-number" }],
    },
    ([value], ctx) => implementation(value as number, ctx),
  );
}

const unaryErfImplementation = createVectorizedFunctionImplementation({
  parameters: [{ kind: "approx-number" }],
  implementation: ([value], ctx) => ctx.numeric.fromNumber(erf(value as number)),
});

const binaryErfImplementation = createVectorizedFunctionImplementation({
  parameters: [{ kind: "approx-number" }, { kind: "approx-number" }],
  implementation: ([lower, upper], ctx) => ctx.numeric.fromNumber(
    erf(upper as number) - erf(lower as number),
  ),
});

// ── Function definitions ──────────────────────────────────────────────────────

export const MATH_SPECIAL_FUNCTIONS: FormulaFunctionDefinition[] = [
  // ERF -----------------------------------------------------------------------
  {
    id: "erf",
    canonicalName: "ERF",
    category: "math",
    localizedNames: { en: ["ERF"], fr: ["ERF"] },
    impl: (args, ctx, evaluate) => {
      if (args.length === 1) return unaryErfImplementation(args, ctx, evaluate);
      if (args.length === 2) return binaryErfImplementation(args, ctx, evaluate);
      return new SpreadsheetError(ErrorType.VALUE);
    },
  },

  // ERF.PRECISE ---------------------------------------------------------------
  defineUnaryApproxMathSpecialFunction(
    {
      id: "erf.precise",
      canonicalName: "ERF.PRECISE",
      category: "math",
      localizedNames: { en: ["ERF.PRECISE"], fr: ["ERF.PRECISE"] },
    },
    (value, ctx) => ctx.numeric.fromNumber(erf(value)),
  ),

  // ERFC ----------------------------------------------------------------------
  defineUnaryApproxMathSpecialFunction(
    {
      id: "erfc",
      canonicalName: "ERFC",
      category: "math",
      localizedNames: { en: ["ERFC"], fr: ["ERFC"] },
    },
    (value, ctx) => ctx.numeric.fromNumber(erfc(value)),
  ),

  // ERFC.PRECISE --------------------------------------------------------------
  defineUnaryApproxMathSpecialFunction(
    {
      id: "erfc.precise",
      canonicalName: "ERFC.PRECISE",
      category: "math",
      localizedNames: { en: ["ERFC.PRECISE"], fr: ["ERFC.PRECISE"] },
    },
    (value, ctx) => ctx.numeric.fromNumber(erfc(value)),
  ),

  // GAMMALN -------------------------------------------------------------------
  defineUnaryApproxMathSpecialFunction(
    {
      id: "gammaln",
      canonicalName: "GAMMALN",
      category: "math",
      localizedNames: { en: ["GAMMALN"], fr: ["LOI.GAMMA.LN"] },
    },
    (value, ctx) => {
      const result = gammaln(value);
      if (!Number.isFinite(result)) return new SpreadsheetError(ErrorType.NUM);
      return ctx.numeric.fromNumber(result);
    },
  ),

  // GAMMALN.PRECISE -----------------------------------------------------------
  defineUnaryApproxMathSpecialFunction(
    {
      id: "gammaln.precise",
      canonicalName: "GAMMALN.PRECISE",
      category: "math",
      localizedNames: { en: ["GAMMALN.PRECISE"], fr: ["GAMMALN.PRECISE"] },
    },
    (value, ctx) => {
      const result = gammaln(value);
      if (!Number.isFinite(result)) return new SpreadsheetError(ErrorType.NUM);
      return ctx.numeric.fromNumber(result);
    },
  ),
];
