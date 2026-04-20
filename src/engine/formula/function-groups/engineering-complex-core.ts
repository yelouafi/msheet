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
];
