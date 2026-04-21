import type { FormulaFunctionDefinition } from "../function-definition";
import { SpreadsheetError, ErrorType, isError } from "../../core/errors";
import { coerceScalarToNumeric, coerceScalarToText } from "../coercion";
import type { CellValue } from "../../core/types";
import { isNumericValue } from "../../numeric";
import type { EvalContext } from "../evaluator";
import {
  isArrayLikeValue,
  materializeFormulaResult,
  type FormulaResult,
} from "../reference-value";
import { liftUnary, liftBinary } from "../array-lifting";

type Suffix = "i" | "j";

interface Complex {
  re: number;
  im: number;
  suffix: Suffix;
}

// -----------------------------------------------------------------------------
// Helpers
// -----------------------------------------------------------------------------

function formatNumber(x: number): string {
  return String(x);
}

/**
 * Format a complex number back to text using the given suffix.
 * Follows Excel conventions:
 *   - "3"       (im == 0)
 *   - "i"       (re == 0, im == 1)
 *   - "-i"      (re == 0, im == -1)
 *   - "4i"      (re == 0)
 *   - "3+4i"    (general)
 *   - "3-i"     (im == -1, re != 0)
 */
function formatComplex(
  re: number,
  im: number,
  suffix: Suffix,
): string | SpreadsheetError {
  if (!Number.isFinite(re) || !Number.isFinite(im)) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  // Normalise -0 so formatting is stable.
  if (Object.is(re, -0)) re = 0;
  if (Object.is(im, -0)) im = 0;

  if (im === 0) return formatNumber(re);
  if (re === 0 && im === 1) return suffix;
  if (re === 0 && im === -1) return "-" + suffix;
  if (re === 0) return formatNumber(im) + suffix;

  const imPart = im === 1 ? "" : im === -1 ? "-" : formatNumber(im);
  const sign = im > 0 ? "+" : "";
  return formatNumber(re) + sign + imPart + suffix;
}

/**
 * Strict regex: captures
 *   group 1: real part (optional)
 *   group 2: imaginary coefficient (optional — empty/"+"/"-" accepted)
 *   group 3: suffix ("i" or "j")
 *
 * A valid complex string is one of:
 *   - real only:       matches group 1 without group 3
 *   - imaginary only:  matches group 3 with optional group 2
 *   - combined:        matches group 1 and group 3 (with optional group 2)
 */
const COMPLEX_RE = /^([+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?)?(?:([+-]?(?:\d+\.?\d*|\.\d+)?(?:[eE][+-]?\d+)?)([ij]))?$/;

function parseComplex(
  input: CellValue,
  ctx: EvalContext,
): Complex | SpreadsheetError {
  if (isError(input)) return input;

  // Numeric input → treat as real only, default suffix "i".
  if (typeof input === "number") {
    if (!Number.isFinite(input)) return new SpreadsheetError(ErrorType.NUM);
    return { re: input, im: 0, suffix: "i" };
  }
  if (isNumericValue(input)) {
    const n = ctx.numeric.toApproxNumber(input);
    if (!Number.isFinite(n)) return new SpreadsheetError(ErrorType.NUM);
    return { re: n, im: 0, suffix: "i" };
  }
  if (typeof input === "boolean") {
    // Excel rejects booleans for complex-number arguments.
    return new SpreadsheetError(ErrorType.VALUE);
  }
  if (input === null) {
    // Blank cell → treat as 0.
    return { re: 0, im: 0, suffix: "i" };
  }

  const raw = coerceScalarToText(input, ctx.numeric);
  const text = raw.trim();
  if (text === "") {
    return new SpreadsheetError(ErrorType.NUM);
  }

  // Reject uppercase I/J explicitly — Excel only accepts lowercase.
  if (/[IJ]/.test(text)) {
    return new SpreadsheetError(ErrorType.NUM);
  }

  // Reject strings that contain both 'i' and 'j' (mixed suffixes in same literal).
  const hasI = text.includes("i");
  const hasJ = text.includes("j");
  if (hasI && hasJ) return new SpreadsheetError(ErrorType.NUM);

  const match = COMPLEX_RE.exec(text);
  if (!match) return new SpreadsheetError(ErrorType.NUM);

  const realPart = match[1];
  const imagCoef = match[2];
  const suffixTok = match[3] as Suffix | undefined;

  // Must match SOMETHING: either a real part, an imaginary suffix, or both.
  if (realPart === undefined && suffixTok === undefined) {
    return new SpreadsheetError(ErrorType.NUM);
  }

  // Pure real (no suffix).
  if (suffixTok === undefined) {
    const re = Number(realPart);
    if (!Number.isFinite(re)) return new SpreadsheetError(ErrorType.NUM);
    return { re, im: 0, suffix: "i" };
  }

  // Has a suffix — figure out which capture holds the imaginary coefficient.
  //
  // The regex is greedy on group 1 (required digits), so strings like "4i"
  // capture group 1 = "4" and group 2 = "". Strings like "3+4i" capture
  // group 1 = "3" and group 2 = "+4".  Strings like "-i" capture group 1
  // undefined and group 2 = "-".
  //
  // Disambiguation rule:
  //   - If group 2 is non-empty (contains at least a sign or digits),
  //     then group 1 (if present) is the real part and group 2 supplies the
  //     imaginary coefficient.  (Examples: "3+i" → re=3, im=1; "3+4i" →
  //     re=3, im=4; "-i" → re=0, im=-1.)
  //   - If group 2 is empty, then group 1 (if present) is the imaginary
  //     coefficient and the real part is zero.  (Examples: "4i" → re=0,
  //     im=4; "-4i" → re=0, im=-4; "i" → re=0, im=1.)
  let re: number;
  let im: number;

  const group2NonEmpty = imagCoef !== undefined && imagCoef !== "";

  if (group2NonEmpty) {
    // realPart is the real part; imagCoef supplies the imaginary coefficient.
    if (realPart === undefined || realPart === "") {
      re = 0;
    } else {
      const parsedRe = Number(realPart);
      if (!Number.isFinite(parsedRe)) return new SpreadsheetError(ErrorType.NUM);
      re = parsedRe;
    }

    if (imagCoef === "+") {
      im = 1;
    } else if (imagCoef === "-") {
      im = -1;
    } else {
      const parsedIm = Number(imagCoef);
      if (!Number.isFinite(parsedIm)) return new SpreadsheetError(ErrorType.NUM);
      im = parsedIm;
    }
  } else {
    // Pure imaginary: realPart (if any) is the imaginary coefficient.
    re = 0;
    if (realPart === undefined || realPart === "") {
      im = 1;
    } else {
      const parsed = Number(realPart);
      if (!Number.isFinite(parsed)) return new SpreadsheetError(ErrorType.NUM);
      im = parsed;
    }
  }

  return { re, im, suffix: suffixTok };
}

/**
 * Resolve a scalar CellValue from a formula result, reducing arrays/references
 * to their top-left cell (complex-number functions in Excel take scalar inputs).
 */
function resolveScalar(value: FormulaResult): CellValue | SpreadsheetError {
  if (isError(value)) return value;
  if (isArrayLikeValue(value)) {
    return materializeFormulaResult(value);
  }
  return value;
}

function parseComplexArg(
  value: FormulaResult,
  ctx: EvalContext,
): Complex | SpreadsheetError {
  const scalar = resolveScalar(value);
  if (isError(scalar)) return scalar;
  return parseComplex(scalar, ctx);
}

/**
 * Resolve the output suffix for a binary complex function.  Mirrors IMSUB's
 * rule: if both operands carry a non-zero imaginary component they must share
 * a suffix family; otherwise the non-zero side's suffix wins; otherwise "i".
 */
function combineBinarySuffix(
  a: Complex,
  b: Complex,
): Suffix | SpreadsheetError {
  if (a.im !== 0 && b.im !== 0) {
    if (a.suffix !== b.suffix) return new SpreadsheetError(ErrorType.VALUE);
    return a.suffix;
  }
  if (a.im !== 0) return a.suffix;
  if (b.im !== 0) return b.suffix;
  return "i";
}

/**
 * Complex multiplication: (a+bi)(c+di) = (ac-bd) + (ad+bc)i.
 */
function complexMul(a: Complex, b: Complex): { re: number; im: number } {
  return {
    re: a.re * b.re - a.im * b.im,
    im: a.re * b.im + a.im * b.re,
  };
}

/**
 * Complex division with the denominator-zero guard.
 */
function complexDiv(
  a: Complex,
  b: Complex,
): { re: number; im: number } | SpreadsheetError {
  const denom = b.re * b.re + b.im * b.im;
  if (denom === 0) return new SpreadsheetError(ErrorType.NUM);
  return {
    re: (a.re * b.re + a.im * b.im) / denom,
    im: (a.im * b.re - a.re * b.im) / denom,
  };
}

/**
 * Complex exponential: exp(re+im·i) = e^re · (cos(im) + i·sin(im)).
 */
function complexExp(z: Complex): { re: number; im: number } {
  const k = Math.exp(z.re);
  return { re: k * Math.cos(z.im), im: k * Math.sin(z.im) };
}

/**
 * Principal natural logarithm: ln|z| + i·arg(z), arg ∈ (-π, π].
 * Returns #NUM! when z = 0.
 */
function complexLn(
  z: Complex,
): { re: number; im: number } | SpreadsheetError {
  const r = Math.hypot(z.re, z.im);
  if (r === 0) return new SpreadsheetError(ErrorType.NUM);
  return { re: Math.log(r), im: Math.atan2(z.im, z.re) };
}

/**
 * Runs `op` on the parsed complex value of a single argument and formats the
 * result with the input's suffix.  Handles unary element-wise lifting.
 */
function unaryComplexImpl(
  argValue: FormulaResult,
  ctx: EvalContext,
  op: (z: Complex) => { re: number; im: number } | SpreadsheetError,
): FormulaResult {
  return liftUnary(argValue, (cell) => {
    const parsed = parseComplex(cell, ctx);
    if (isError(parsed)) return parsed;
    const result = op(parsed);
    if (isError(result)) return result;
    return formatComplex(result.re, result.im, parsed.suffix);
  });
}

/**
 * Runs `op` on two parsed complex values and formats the result using the
 * binary suffix rule.  Handles binary element-wise lifting.
 */
function binaryComplexImpl(
  leftValue: FormulaResult,
  rightValue: FormulaResult,
  ctx: EvalContext,
  op: (
    a: Complex,
    b: Complex,
  ) => { re: number; im: number } | SpreadsheetError,
): FormulaResult {
  return liftBinary(leftValue, rightValue, (leftCell, rightCell) => {
    const a = parseComplex(leftCell, ctx);
    if (isError(a)) return a;
    const b = parseComplex(rightCell, ctx);
    if (isError(b)) return b;
    const suffix = combineBinarySuffix(a, b);
    if (isError(suffix)) return suffix;
    const result = op(a, b);
    if (isError(result)) return result;
    return formatComplex(result.re, result.im, suffix);
  });
}

// -----------------------------------------------------------------------------
// Function implementations
// -----------------------------------------------------------------------------

export const ENGINEERING_COMPLEX_CORE_FUNCTIONS: FormulaFunctionDefinition[] = [
  {
    id: "complex",
    canonicalName: "COMPLEX",
    category: "engineering",
    localizedNames: {
      en: ["COMPLEX"],
      fr: ["COMPLEXE"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length < 2 || args.length > 3) {
        return new SpreadsheetError(ErrorType.VALUE);
      }
      const realVal = evaluate(args[0], ctx);
      const imagVal = evaluate(args[1], ctx);
      const realScalar = resolveScalar(realVal);
      if (isError(realScalar)) return realScalar;
      const imagScalar = resolveScalar(imagVal);
      if (isError(imagScalar)) return imagScalar;

      if (typeof realScalar === "boolean" || typeof imagScalar === "boolean") {
        return new SpreadsheetError(ErrorType.VALUE);
      }

      const realNumeric = coerceScalarToNumeric(realScalar, ctx.numeric);
      if (isError(realNumeric)) return realNumeric;
      const imagNumeric = coerceScalarToNumeric(imagScalar, ctx.numeric);
      if (isError(imagNumeric)) return imagNumeric;

      let suffix: Suffix = "i";
      if (args.length === 3) {
        const suffixVal = evaluate(args[2], ctx);
        const suffixScalar = resolveScalar(suffixVal);
        if (isError(suffixScalar)) return suffixScalar;
        // Blank/null suffix defaults to "i" in Excel.
        if (suffixScalar === null) {
          suffix = "i";
        } else {
          if (typeof suffixScalar !== "string") {
            return new SpreadsheetError(ErrorType.VALUE);
          }
          if (suffixScalar !== "i" && suffixScalar !== "j") {
            return new SpreadsheetError(ErrorType.VALUE);
          }
          suffix = suffixScalar;
        }
      }

      const re = ctx.numeric.toApproxNumber(realNumeric);
      const im = ctx.numeric.toApproxNumber(imagNumeric);
      return formatComplex(re, im, suffix);
    },
  },

  {
    id: "imreal",
    canonicalName: "IMREAL",
    category: "engineering",
    localizedNames: {
      en: ["IMREAL"],
      fr: ["COMPLEXE.REEL"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const parsed = parseComplexArg(evaluate(args[0], ctx), ctx);
      if (isError(parsed)) return parsed;
      return ctx.numeric.fromNumber(parsed.re);
    },
  },

  {
    id: "imaginary",
    canonicalName: "IMAGINARY",
    category: "engineering",
    localizedNames: {
      en: ["IMAGINARY"],
      fr: ["COMPLEXE.IMAGINAIRE"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const parsed = parseComplexArg(evaluate(args[0], ctx), ctx);
      if (isError(parsed)) return parsed;
      return ctx.numeric.fromNumber(parsed.im);
    },
  },

  {
    id: "imabs",
    canonicalName: "IMABS",
    category: "engineering",
    localizedNames: {
      en: ["IMABS"],
      fr: ["COMPLEXE.MODULE"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const parsed = parseComplexArg(evaluate(args[0], ctx), ctx);
      if (isError(parsed)) return parsed;
      const modulus = Math.hypot(parsed.re, parsed.im);
      if (!Number.isFinite(modulus)) {
        return new SpreadsheetError(ErrorType.NUM);
      }
      return ctx.numeric.fromNumber(modulus);
    },
  },

  {
    id: "imargument",
    canonicalName: "IMARGUMENT",
    category: "engineering",
    localizedNames: {
      en: ["IMARGUMENT"],
      fr: ["COMPLEXE.ARGUMENT"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const parsed = parseComplexArg(evaluate(args[0], ctx), ctx);
      if (isError(parsed)) return parsed;
      if (parsed.re === 0 && parsed.im === 0) {
        return new SpreadsheetError(ErrorType.DIV0);
      }
      return ctx.numeric.fromNumber(Math.atan2(parsed.im, parsed.re));
    },
  },

  {
    id: "imconjugate",
    canonicalName: "IMCONJUGATE",
    category: "engineering",
    localizedNames: {
      en: ["IMCONJUGATE"],
      fr: ["COMPLEXE.CONJUGUE"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const parsed = parseComplexArg(evaluate(args[0], ctx), ctx);
      if (isError(parsed)) return parsed;
      return formatComplex(parsed.re, -parsed.im, parsed.suffix);
    },
  },

  {
    id: "imsum",
    canonicalName: "IMSUM",
    category: "engineering",
    localizedNames: {
      en: ["IMSUM"],
      fr: ["COMPLEXE.SOMME"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length < 1) return new SpreadsheetError(ErrorType.VALUE);
      let sumRe = 0;
      let sumIm = 0;
      let resolvedSuffix: Suffix | null = null;
      for (const arg of args) {
        const parsed = parseComplexArg(evaluate(arg, ctx), ctx);
        if (isError(parsed)) return parsed;
        // Only arguments that actually have an imaginary component (non-zero) or
        // come from a string with a suffix determine the output suffix family.
        if (parsed.im !== 0) {
          if (resolvedSuffix === null) {
            resolvedSuffix = parsed.suffix;
          } else if (resolvedSuffix !== parsed.suffix) {
            return new SpreadsheetError(ErrorType.VALUE);
          }
        }
        sumRe += parsed.re;
        sumIm += parsed.im;
      }
      return formatComplex(sumRe, sumIm, resolvedSuffix ?? "i");
    },
  },

  {
    id: "imsub",
    canonicalName: "IMSUB",
    category: "engineering",
    localizedNames: {
      en: ["IMSUB"],
      fr: ["COMPLEXE.DIFFERENCE"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 2) return new SpreadsheetError(ErrorType.VALUE);
      const a = parseComplexArg(evaluate(args[0], ctx), ctx);
      if (isError(a)) return a;
      const b = parseComplexArg(evaluate(args[1], ctx), ctx);
      if (isError(b)) return b;
      let suffix: Suffix = "i";
      if (a.im !== 0 && b.im !== 0) {
        if (a.suffix !== b.suffix) return new SpreadsheetError(ErrorType.VALUE);
        suffix = a.suffix;
      } else if (a.im !== 0) {
        suffix = a.suffix;
      } else if (b.im !== 0) {
        suffix = b.suffix;
      }
      return formatComplex(a.re - b.re, a.im - b.im, suffix);
    },
  },

  // ---------------------------------------------------------------------------
  // Exponential / logarithmic / power
  // ---------------------------------------------------------------------------

  {
    id: "imexp",
    canonicalName: "IMEXP",
    category: "engineering",
    localizedNames: {
      en: ["IMEXP"],
      fr: ["COMPLEXE.EXP"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      return unaryComplexImpl(evaluate(args[0], ctx), ctx, complexExp);
    },
  },

  {
    id: "imln",
    canonicalName: "IMLN",
    category: "engineering",
    localizedNames: {
      en: ["IMLN"],
      fr: ["COMPLEXE.LN"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      return unaryComplexImpl(evaluate(args[0], ctx), ctx, complexLn);
    },
  },

  {
    id: "imlog10",
    canonicalName: "IMLOG10",
    category: "engineering",
    localizedNames: {
      en: ["IMLOG10"],
      fr: ["COMPLEXE.LOG10"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const ln10 = Math.LN10;
      return unaryComplexImpl(evaluate(args[0], ctx), ctx, (z) => {
        const lnZ = complexLn(z);
        if (isError(lnZ)) return lnZ;
        return { re: lnZ.re / ln10, im: lnZ.im / ln10 };
      });
    },
  },

  {
    id: "imlog2",
    canonicalName: "IMLOG2",
    category: "engineering",
    localizedNames: {
      en: ["IMLOG2"],
      fr: ["COMPLEXE.LOG2"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const ln2 = Math.LN2;
      return unaryComplexImpl(evaluate(args[0], ctx), ctx, (z) => {
        const lnZ = complexLn(z);
        if (isError(lnZ)) return lnZ;
        return { re: lnZ.re / ln2, im: lnZ.im / ln2 };
      });
    },
  },

  {
    id: "imsqrt",
    canonicalName: "IMSQRT",
    category: "engineering",
    localizedNames: {
      en: ["IMSQRT"],
      fr: ["COMPLEXE.RACINE"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      return unaryComplexImpl(evaluate(args[0], ctx), ctx, (z) => {
        // Principal square root: non-negative real part.
        if (z.re === 0 && z.im === 0) return { re: 0, im: 0 };
        // Numerically stable principal root:
        //   sqrt(re + im·i) = sqrt((|z| + re)/2) + sign(im)·sqrt((|z| − re)/2)·i
        // This avoids the small spurious real component that Math.cos(π/2)
        // introduces when `z` is a strictly negative real.
        const modulus = Math.hypot(z.re, z.im);
        const realPart = Math.sqrt((modulus + z.re) / 2);
        const imagMagnitude = Math.sqrt((modulus - z.re) / 2);
        const imagPart = z.im < 0 ? -imagMagnitude : imagMagnitude;
        return { re: realPart, im: imagPart };
      });
    },
  },

  {
    id: "impower",
    canonicalName: "IMPOWER",
    category: "engineering",
    localizedNames: {
      en: ["IMPOWER"],
      fr: ["COMPLEXE.PUISSANCE"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 2) return new SpreadsheetError(ErrorType.VALUE);
      const zArg = evaluate(args[0], ctx);
      const nArg = evaluate(args[1], ctx);
      return liftBinary(zArg, nArg, (zCell, nCell) => {
        const z = parseComplex(zCell, ctx);
        if (isError(z)) return z;
        // n is a real number — reject booleans, coerce numerics/text.
        if (typeof nCell === "boolean") {
          return new SpreadsheetError(ErrorType.VALUE);
        }
        const nNumeric = coerceScalarToNumeric(nCell, ctx.numeric);
        if (isError(nNumeric)) return nNumeric;
        const n = ctx.numeric.toApproxNumber(nNumeric);
        if (!Number.isFinite(n)) return new SpreadsheetError(ErrorType.NUM);

        if (z.re === 0 && z.im === 0) {
          if (n <= 0) return new SpreadsheetError(ErrorType.NUM);
          return formatComplex(0, 0, z.suffix);
        }

        // z^n = exp(n · ln z) using the principal branch of ln.
        const lnZ = complexLn(z);
        if (isError(lnZ)) return lnZ;
        const product = { re: n * lnZ.re, im: n * lnZ.im };
        const result = complexExp({ re: product.re, im: product.im, suffix: z.suffix });
        return formatComplex(result.re, result.im, z.suffix);
      });
    },
  },

  // ---------------------------------------------------------------------------
  // Multiplication / division
  // ---------------------------------------------------------------------------

  {
    id: "imdiv",
    canonicalName: "IMDIV",
    category: "engineering",
    localizedNames: {
      en: ["IMDIV"],
      fr: ["COMPLEXE.DIV"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 2) return new SpreadsheetError(ErrorType.VALUE);
      return binaryComplexImpl(
        evaluate(args[0], ctx),
        evaluate(args[1], ctx),
        ctx,
        complexDiv,
      );
    },
  },

  {
    id: "improduct",
    canonicalName: "IMPRODUCT",
    category: "engineering",
    localizedNames: {
      en: ["IMPRODUCT"],
      fr: ["COMPLEXE.PRODUIT"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length < 1) return new SpreadsheetError(ErrorType.VALUE);
      let re = 1;
      let im = 0;
      let resolvedSuffix: Suffix | null = null;
      for (const arg of args) {
        const parsed = parseComplexArg(evaluate(arg, ctx), ctx);
        if (isError(parsed)) return parsed;
        // Only arguments that carry a non-zero imaginary component influence
        // the output suffix family; mixed i/j among imaginary operands errors.
        if (parsed.im !== 0) {
          if (resolvedSuffix === null) {
            resolvedSuffix = parsed.suffix;
          } else if (resolvedSuffix !== parsed.suffix) {
            return new SpreadsheetError(ErrorType.VALUE);
          }
        }
        const next = complexMul({ re, im, suffix: resolvedSuffix ?? "i" }, parsed);
        re = next.re;
        im = next.im;
      }
      return formatComplex(re, im, resolvedSuffix ?? "i");
    },
  },

  // ---------------------------------------------------------------------------
  // Trigonometric
  // ---------------------------------------------------------------------------

  {
    id: "imsin",
    canonicalName: "IMSIN",
    category: "engineering",
    localizedNames: {
      en: ["IMSIN"],
      fr: ["COMPLEXE.SIN"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      return unaryComplexImpl(evaluate(args[0], ctx), ctx, (z) => ({
        // sin(a+bi) = sin a·cosh b + i·cos a·sinh b
        re: Math.sin(z.re) * Math.cosh(z.im),
        im: Math.cos(z.re) * Math.sinh(z.im),
      }));
    },
  },

  {
    id: "imcos",
    canonicalName: "IMCOS",
    category: "engineering",
    localizedNames: {
      en: ["IMCOS"],
      fr: ["COMPLEXE.COS"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      return unaryComplexImpl(evaluate(args[0], ctx), ctx, (z) => ({
        // cos(a+bi) = cos a·cosh b − i·sin a·sinh b
        re: Math.cos(z.re) * Math.cosh(z.im),
        im: -Math.sin(z.re) * Math.sinh(z.im),
      }));
    },
  },

  {
    id: "imtan",
    canonicalName: "IMTAN",
    category: "engineering",
    localizedNames: {
      en: ["IMTAN"],
      fr: ["COMPLEXE.TAN"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      return unaryComplexImpl(evaluate(args[0], ctx), ctx, (z) => {
        // tan = sin / cos.
        const s = {
          re: Math.sin(z.re) * Math.cosh(z.im),
          im: Math.cos(z.re) * Math.sinh(z.im),
        };
        const c = {
          re: Math.cos(z.re) * Math.cosh(z.im),
          im: -Math.sin(z.re) * Math.sinh(z.im),
        };
        const denom = c.re * c.re + c.im * c.im;
        if (denom === 0) return new SpreadsheetError(ErrorType.NUM);
        return {
          re: (s.re * c.re + s.im * c.im) / denom,
          im: (s.im * c.re - s.re * c.im) / denom,
        };
      });
    },
  },

  {
    id: "imcot",
    canonicalName: "IMCOT",
    category: "engineering",
    localizedNames: {
      en: ["IMCOT"],
      fr: ["COMPLEXE.COT"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      return unaryComplexImpl(evaluate(args[0], ctx), ctx, (z) => {
        // cot = cos / sin.
        const s = {
          re: Math.sin(z.re) * Math.cosh(z.im),
          im: Math.cos(z.re) * Math.sinh(z.im),
        };
        const c = {
          re: Math.cos(z.re) * Math.cosh(z.im),
          im: -Math.sin(z.re) * Math.sinh(z.im),
        };
        const denom = s.re * s.re + s.im * s.im;
        if (denom === 0) return new SpreadsheetError(ErrorType.NUM);
        return {
          re: (c.re * s.re + c.im * s.im) / denom,
          im: (c.im * s.re - c.re * s.im) / denom,
        };
      });
    },
  },

  {
    id: "imcsc",
    canonicalName: "IMCSC",
    category: "engineering",
    localizedNames: {
      en: ["IMCSC"],
      fr: ["COMPLEXE.CSC"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      return unaryComplexImpl(evaluate(args[0], ctx), ctx, (z) => {
        // csc = 1 / sin.
        const s = {
          re: Math.sin(z.re) * Math.cosh(z.im),
          im: Math.cos(z.re) * Math.sinh(z.im),
        };
        const denom = s.re * s.re + s.im * s.im;
        if (denom === 0) return new SpreadsheetError(ErrorType.NUM);
        return { re: s.re / denom, im: -s.im / denom };
      });
    },
  },

  {
    id: "imsec",
    canonicalName: "IMSEC",
    category: "engineering",
    localizedNames: {
      en: ["IMSEC"],
      fr: ["COMPLEXE.SEC"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      return unaryComplexImpl(evaluate(args[0], ctx), ctx, (z) => {
        // sec = 1 / cos.
        const c = {
          re: Math.cos(z.re) * Math.cosh(z.im),
          im: -Math.sin(z.re) * Math.sinh(z.im),
        };
        const denom = c.re * c.re + c.im * c.im;
        if (denom === 0) return new SpreadsheetError(ErrorType.NUM);
        return { re: c.re / denom, im: -c.im / denom };
      });
    },
  },

  // ---------------------------------------------------------------------------
  // Hyperbolic
  // ---------------------------------------------------------------------------

  {
    id: "imsinh",
    canonicalName: "IMSINH",
    category: "engineering",
    localizedNames: {
      en: ["IMSINH"],
      fr: ["COMPLEXE.SINH"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      return unaryComplexImpl(evaluate(args[0], ctx), ctx, (z) => ({
        // sinh(a+bi) = sinh a·cos b + i·cosh a·sin b
        re: Math.sinh(z.re) * Math.cos(z.im),
        im: Math.cosh(z.re) * Math.sin(z.im),
      }));
    },
  },

  {
    id: "imcosh",
    canonicalName: "IMCOSH",
    category: "engineering",
    localizedNames: {
      en: ["IMCOSH"],
      fr: ["COMPLEXE.COSH"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      return unaryComplexImpl(evaluate(args[0], ctx), ctx, (z) => ({
        // cosh(a+bi) = cosh a·cos b + i·sinh a·sin b
        re: Math.cosh(z.re) * Math.cos(z.im),
        im: Math.sinh(z.re) * Math.sin(z.im),
      }));
    },
  },

  {
    id: "imtanh",
    canonicalName: "IMTANH",
    category: "engineering",
    localizedNames: {
      en: ["IMTANH"],
      fr: ["COMPLEXE.TANH"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      return unaryComplexImpl(evaluate(args[0], ctx), ctx, (z) => {
        const s = {
          re: Math.sinh(z.re) * Math.cos(z.im),
          im: Math.cosh(z.re) * Math.sin(z.im),
        };
        const c = {
          re: Math.cosh(z.re) * Math.cos(z.im),
          im: Math.sinh(z.re) * Math.sin(z.im),
        };
        const denom = c.re * c.re + c.im * c.im;
        if (denom === 0) return new SpreadsheetError(ErrorType.NUM);
        return {
          re: (s.re * c.re + s.im * c.im) / denom,
          im: (s.im * c.re - s.re * c.im) / denom,
        };
      });
    },
  },

  {
    id: "imcoth",
    canonicalName: "IMCOTH",
    category: "engineering",
    localizedNames: {
      en: ["IMCOTH"],
      fr: ["COMPLEXE.COTH"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      return unaryComplexImpl(evaluate(args[0], ctx), ctx, (z) => {
        const s = {
          re: Math.sinh(z.re) * Math.cos(z.im),
          im: Math.cosh(z.re) * Math.sin(z.im),
        };
        const c = {
          re: Math.cosh(z.re) * Math.cos(z.im),
          im: Math.sinh(z.re) * Math.sin(z.im),
        };
        const denom = s.re * s.re + s.im * s.im;
        if (denom === 0) return new SpreadsheetError(ErrorType.NUM);
        return {
          re: (c.re * s.re + c.im * s.im) / denom,
          im: (c.im * s.re - c.re * s.im) / denom,
        };
      });
    },
  },

  {
    id: "imcsch",
    canonicalName: "IMCSCH",
    category: "engineering",
    localizedNames: {
      en: ["IMCSCH"],
      fr: ["COMPLEXE.CSCH"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      return unaryComplexImpl(evaluate(args[0], ctx), ctx, (z) => {
        const s = {
          re: Math.sinh(z.re) * Math.cos(z.im),
          im: Math.cosh(z.re) * Math.sin(z.im),
        };
        const denom = s.re * s.re + s.im * s.im;
        if (denom === 0) return new SpreadsheetError(ErrorType.NUM);
        return { re: s.re / denom, im: -s.im / denom };
      });
    },
  },

  {
    id: "imsech",
    canonicalName: "IMSECH",
    category: "engineering",
    localizedNames: {
      en: ["IMSECH"],
      fr: ["COMPLEXE.SECH"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      return unaryComplexImpl(evaluate(args[0], ctx), ctx, (z) => {
        const c = {
          re: Math.cosh(z.re) * Math.cos(z.im),
          im: Math.sinh(z.re) * Math.sin(z.im),
        };
        const denom = c.re * c.re + c.im * c.im;
        if (denom === 0) return new SpreadsheetError(ErrorType.NUM);
        return { re: c.re / denom, im: -c.im / denom };
      });
    },
  },
];
