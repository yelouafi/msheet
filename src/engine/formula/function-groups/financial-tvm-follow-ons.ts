import type { CellValue } from "../../core/types";
import type {
  FormulaFunctionDefinition,
  FormulaFunctionParameter,
} from "../function-definition";
import { SpreadsheetError, ErrorType, isError } from "../../core/errors";
import { coerceToNumeric, coerceScalarToNumeric } from "../coercion";
import { isArrayLikeValue, type FormulaResult } from "../reference-value";
import { isNumericValue } from "../../numeric";
import {
  defineVectorizedFormulaFunction,
  type VectorizedFormulaFunctionArgument,
} from "../function-runner";

/**
 * Simple Newton-Raphson solver shared by RATE / IRR / XIRR (batch 34) and
 * reused by YIELD / YIELDMAT / ODDFYIELD / ODDLYIELD (batch 39). Returns a
 * #NUM! error when the iteration fails to converge within `maxIter` steps,
 * when the derivative collapses to zero, or when the iterate becomes
 * non-finite.
 */
export function newtonSolve(
  f: (x: number) => number,
  fprime: (x: number) => number,
  x0: number,
  { maxIter, tolerance }: { maxIter: number; tolerance: number },
): number | SpreadsheetError {
  let x = x0;
  for (let i = 0; i < maxIter; i++) {
    const fx = f(x);
    if (!Number.isFinite(fx)) return new SpreadsheetError(ErrorType.NUM);
    if (Math.abs(fx) < tolerance) return x;
    const fpx = fprime(x);
    if (!Number.isFinite(fpx) || fpx === 0) {
      return new SpreadsheetError(ErrorType.NUM);
    }
    const next = x - fx / fpx;
    if (!Number.isFinite(next)) return new SpreadsheetError(ErrorType.NUM);
    if (Math.abs(next - x) < tolerance) return next;
    x = next;
  }
  return new SpreadsheetError(ErrorType.NUM);
}

type FinancialEvalContext = Parameters<FormulaFunctionDefinition["impl"]>[1];
type FinancialTvmFollowOnFunctionBase = Omit<FormulaFunctionDefinition, "impl" | "parameters">;

function defineVectorizedFinancialTvmFollowOnFunction(
  definition: FinancialTvmFollowOnFunctionBase & {
    parameters?: readonly FormulaFunctionParameter[];
    propagateErrors?: boolean;
  },
  implementation: (
    args: readonly VectorizedFormulaFunctionArgument[],
    ctx: FinancialEvalContext,
  ) => CellValue,
): FormulaFunctionDefinition {
  return defineVectorizedFormulaFunction<FinancialEvalContext>(definition, implementation);
}

function toFiniteNumericResult(
  value: number,
  ctx: FinancialEvalContext,
): CellValue {
  if (!Number.isFinite(value)) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  return ctx.numeric.fromNumber(value);
}

/**
 * Compute PMT for a fixed rate/nper/pv/fv/type. Mirrors the PMT function-group impl.
 * Returns a number or a SpreadsheetError when the underlying math is undefined.
 */
function computePmt(
  rate: number,
  nper: number,
  pv: number,
  fv: number,
  type: number,
): number | SpreadsheetError {
  if (rate === 0) {
    if (nper === 0) return new SpreadsheetError(ErrorType.DIV0);
    return -(pv + fv) / nper;
  }
  const factor = Math.pow(1 + rate, nper);
  const denom = (1 + rate * type) * (factor - 1);
  if (denom === 0) return new SpreadsheetError(ErrorType.DIV0);
  return -((pv * factor + fv) * rate) / denom;
}

/**
 * Compute IPMT (interest portion of payment in period `per`) for the given
 * rate/per/nper/pv/fv/type. Matches Excel's conventions.
 */
function computeIpmt(
  rate: number,
  per: number,
  nper: number,
  pv: number,
  fv: number,
  type: number,
): number | SpreadsheetError {
  if (per < 1 || per > nper) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  // Payments at beginning of period and first period: no interest has accrued.
  if (type === 1 && per === 1) return 0;

  const pmt = computePmt(rate, nper, pv, fv, type);
  if (typeof pmt !== "number") return pmt;

  if (rate === 0) {
    // No interest with zero rate.
    return 0;
  }

  // Balance at the start of period `per` for type=0:
  //   pv*(1+rate)^(per-1) + pmt * ((1+rate)^(per-1) - 1) / rate
  // Interest (type=0) = -balance * rate.
  const exp = Math.pow(1 + rate, per - 1);
  const balance = pv * exp + pmt * ((exp - 1) / rate);
  const interestType0 = -balance * rate;

  if (type === 1) {
    // For type=1 and per>=2, Excel's IPMT equals IPMT_type0 / (1 + rate).
    return interestType0 / (1 + rate);
  }
  return interestType0;
}

/**
 * Coerce a direct scalar NPV argument (not from a range). Booleans and text
 * should be coerced to numbers, matching Excel's behavior for explicit args.
 */
function coerceDirectNpvScalar(
  value: CellValue,
  ctx: FinancialEvalContext,
): number | SpreadsheetError | null {
  if (value === null || value === "") return null;
  const numeric = coerceScalarToNumeric(value, ctx.numeric);
  if (isError(numeric)) return numeric;
  return ctx.numeric.toApproxNumber(numeric);
}

/**
 * Collect NPV values from a FormulaResult. Range-sourced booleans/strings/blanks
 * are silently skipped (Excel behavior); scalar direct args coerce.
 */
function collectNpvValues(
  result: FormulaResult,
  ctx: FinancialEvalContext,
  out: number[],
): SpreadsheetError | null {
  if (isArrayLikeValue(result)) {
    for (const row of result.values) {
      for (const cell of row) {
        if (isError(cell)) return cell;
        if (cell === null) continue;
        if (typeof cell === "boolean") continue;
        if (typeof cell === "string") continue;
        if (typeof cell === "number" || isNumericValue(cell)) {
          const numeric = coerceScalarToNumeric(cell, ctx.numeric);
          if (isError(numeric)) return numeric;
          out.push(ctx.numeric.toApproxNumber(numeric));
          continue;
        }
        // Anything else: skip.
      }
    }
    return null;
  }
  if (isError(result)) return result;
  const coerced = coerceDirectNpvScalar(result as CellValue, ctx);
  if (coerced === null) return null;
  if (isError(coerced)) return coerced;
  out.push(coerced);
  return null;
}

export const FINANCIAL_TVM_FOLLOW_ONS_FUNCTIONS: FormulaFunctionDefinition[] = [
  defineVectorizedFinancialTvmFollowOnFunction(
    {
      id: "ppmt",
      canonicalName: "PPMT",
      category: "financial",
      localizedNames: {
        en: ["PPMT"],
        fr: ["PRINCPER"],
      },
      parameters: [
        { kind: "approx-number" },
        { kind: "approx-number" },
        { kind: "approx-number" },
        { kind: "approx-number" },
        { kind: "approx-number", optional: true, defaultValue: 0 },
        { kind: "approx-number", optional: true, defaultValue: 0 },
      ],
    },
    ([rate, per, nper, pv, fv, type], ctx) => {
      if ((per as number) < 1 || (per as number) > (nper as number)) {
        return new SpreadsheetError(ErrorType.NUM);
      }
      const pmt = computePmt(
        rate as number,
        nper as number,
        pv as number,
        fv as number,
        type as number,
      );
      if (typeof pmt !== "number") return pmt;
      const ipmt = computeIpmt(
        rate as number,
        per as number,
        nper as number,
        pv as number,
        fv as number,
        type as number,
      );
      if (typeof ipmt !== "number") return ipmt;
      return toFiniteNumericResult(pmt - ipmt, ctx);
    },
  ),
  defineVectorizedFinancialTvmFollowOnFunction(
    {
      id: "ipmt",
      canonicalName: "IPMT",
      category: "financial",
      localizedNames: {
        en: ["IPMT"],
        fr: ["INTPER"],
      },
      parameters: [
        { kind: "approx-number" },
        { kind: "approx-number" },
        { kind: "approx-number" },
        { kind: "approx-number" },
        { kind: "approx-number", optional: true, defaultValue: 0 },
        { kind: "approx-number", optional: true, defaultValue: 0 },
      ],
    },
    ([rate, per, nper, pv, fv, type], ctx) => {
      const result = computeIpmt(
        rate as number,
        per as number,
        nper as number,
        pv as number,
        fv as number,
        type as number,
      );
      if (typeof result !== "number") return result;
      return toFiniteNumericResult(result, ctx);
    },
  ),
  defineVectorizedFinancialTvmFollowOnFunction(
    {
      id: "ispmt",
      canonicalName: "ISPMT",
      category: "financial",
      localizedNames: {
        en: ["ISPMT"],
        fr: ["ISPMT"],
      },
      parameters: [
        { kind: "approx-number" },
        { kind: "approx-number" },
        { kind: "approx-number" },
        { kind: "approx-number" },
      ],
    },
    ([rate, per, nper, pv], ctx) => {
      if ((nper as number) === 0) {
        return new SpreadsheetError(ErrorType.DIV0);
      }
      if ((per as number) < 1 || (per as number) > (nper as number)) {
        return new SpreadsheetError(ErrorType.NUM);
      }
      const result = -(pv as number) * (rate as number) * (1 - (per as number) / (nper as number));
      return toFiniteNumericResult(result, ctx);
    },
  ),
  defineVectorizedFinancialTvmFollowOnFunction(
    {
      id: "effect",
      canonicalName: "EFFECT",
      category: "financial",
      localizedNames: {
        en: ["EFFECT"],
        fr: ["TAUX.EFFECTIF"],
      },
      parameters: [
        { kind: "strict-approx-number" },
        { kind: "strict-approx-number" },
      ],
    },
    ([nominal, nperyRaw], ctx) => {
      const npery = Math.floor(nperyRaw as number);
      if ((nominal as number) <= 0 || npery < 1) {
        return new SpreadsheetError(ErrorType.NUM);
      }
      const result = Math.pow(1 + (nominal as number) / npery, npery) - 1;
      return toFiniteNumericResult(result, ctx);
    },
  ),
  defineVectorizedFinancialTvmFollowOnFunction(
    {
      id: "nominal",
      canonicalName: "NOMINAL",
      category: "financial",
      localizedNames: {
        en: ["NOMINAL"],
        fr: ["TAUX.NOMINAL"],
      },
      parameters: [
        { kind: "strict-approx-number" },
        { kind: "strict-approx-number" },
      ],
    },
    ([effect, nperyRaw], ctx) => {
      const npery = Math.floor(nperyRaw as number);
      if ((effect as number) <= 0 || npery < 1) {
        return new SpreadsheetError(ErrorType.NUM);
      }
      const result = (Math.pow(1 + (effect as number), 1 / npery) - 1) * npery;
      return toFiniteNumericResult(result, ctx);
    },
  ),
  defineVectorizedFinancialTvmFollowOnFunction(
    {
      id: "pduration",
      canonicalName: "PDURATION",
      category: "financial",
      localizedNames: {
        en: ["PDURATION"],
        fr: ["PDURATION"],
      },
      parameters: [
        { kind: "strict-approx-number" },
        { kind: "strict-approx-number" },
        { kind: "strict-approx-number" },
      ],
    },
    ([rate, pv, fv], ctx) => {
      if ((rate as number) <= 0 || (pv as number) <= 0 || (fv as number) <= 0) {
        return new SpreadsheetError(ErrorType.NUM);
      }
      const result = Math.log((fv as number) / (pv as number)) / Math.log(1 + (rate as number));
      return toFiniteNumericResult(result, ctx);
    },
  ),
  {
    id: "npv",
    canonicalName: "NPV",
    category: "financial",
    localizedNames: {
      en: ["NPV"],
      fr: ["VAN"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length < 2) {
        return new SpreadsheetError(ErrorType.VALUE);
      }

      const rateResult = evaluate(args[0], ctx);
      if (isError(rateResult)) return rateResult;
      const rateNumeric = coerceToNumeric(rateResult, ctx.numeric);
      if (isError(rateNumeric)) return rateNumeric;
      const rate = ctx.numeric.toApproxNumber(rateNumeric);

      const values: number[] = [];
      for (let i = 1; i < args.length; i++) {
        const result = evaluate(args[i], ctx);
        const err = collectNpvValues(result, ctx, values);
        if (err) return err;
      }

      let sum = 0;
      const base = 1 + rate;
      for (let k = 0; k < values.length; k++) {
        sum += values[k] / Math.pow(base, k + 1);
      }
      return toFiniteNumericResult(sum, ctx);
    },
  },
  defineVectorizedFinancialTvmFollowOnFunction(
    {
      id: "rate",
      canonicalName: "RATE",
      category: "financial",
      localizedNames: {
        en: ["RATE"],
        fr: ["TAUX"],
      },
      parameters: [
        { kind: "approx-number" },
        { kind: "approx-number" },
        { kind: "approx-number" },
        { kind: "approx-number", optional: true, defaultValue: 0 },
        { kind: "approx-number", optional: true, defaultValue: 0 },
        { kind: "approx-number", optional: true, defaultValue: 0.1 },
      ],
    },
    ([nperRaw, pmtRaw, pvRaw, fvRaw, typeRaw, guessRaw], ctx) => {
      const nper = nperRaw as number;
      const pmt = pmtRaw as number;
      const pv = pvRaw as number;
      const fv = fvRaw as number;
      const type = typeRaw as number;
      const guess = guessRaw as number;

      if (type !== 0 && type !== 1) return new SpreadsheetError(ErrorType.NUM);
      if (nper <= 0) return new SpreadsheetError(ErrorType.NUM);

      // Annuity residual and its derivative w.r.t. r. At r == 0 we use the
      // degenerate limit (pv + pmt*nper + fv) and a finite-difference proxy
      // for the derivative to avoid NaN.
      const residual = (r: number): number => {
        if (r === 0) return pv + pmt * nper + fv;
        const factor = Math.pow(1 + r, nper);
        return pv * factor + pmt * (1 + r * type) * (factor - 1) / r + fv;
      };
      const derivative = (r: number): number => {
        if (r === 0) {
          const h = 1e-6;
          return (residual(h) - residual(-h)) / (2 * h);
        }
        const factor = Math.pow(1 + r, nper);
        const factorPrime = nper * Math.pow(1 + r, nper - 1);
        // d/dr [ pmt * (1 + r*type) * (factor - 1)/r ]
        const annuityTerm = (factor - 1) / r;
        const annuityTermPrime =
          (factorPrime * r - (factor - 1)) / (r * r);
        const annuityPart =
          pmt * type * annuityTerm
          + pmt * (1 + r * type) * annuityTermPrime;
        return pv * factorPrime + annuityPart;
      };

      const solution = newtonSolve(residual, derivative, guess, {
        maxIter: 20,
        tolerance: 1e-7,
      });
      if (isError(solution)) return solution;
      // Excel treats roots outside the physically meaningful compounding
      // domain (1 + r <= 0) as non-convergent.
      if (1 + solution <= 0) return new SpreadsheetError(ErrorType.NUM);
      return toFiniteNumericResult(solution, ctx);
    },
  ),
  {
    id: "irr",
    canonicalName: "IRR",
    category: "financial",
    localizedNames: {
      en: ["IRR"],
      fr: ["TRI"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length < 1 || args.length > 2) {
        return new SpreadsheetError(ErrorType.VALUE);
      }
      const valuesResult = evaluate(args[0], ctx);
      if (isError(valuesResult)) return valuesResult;

      const values: number[] = [];
      const collectErr = collectNpvValues(valuesResult, ctx, values);
      if (collectErr) return collectErr;
      if (values.length < 2) return new SpreadsheetError(ErrorType.NUM);
      let hasPos = false;
      let hasNeg = false;
      for (const v of values) {
        if (v > 0) hasPos = true;
        else if (v < 0) hasNeg = true;
      }
      if (!hasPos || !hasNeg) return new SpreadsheetError(ErrorType.NUM);

      let guess = 0.1;
      if (args.length === 2) {
        const guessResult = evaluate(args[1], ctx);
        if (isError(guessResult)) return guessResult;
        if (guessResult === null || guessResult === "") {
          guess = 0.1;
        } else {
          const numeric = coerceToNumeric(guessResult, ctx.numeric);
          if (isError(numeric)) return numeric;
          guess = ctx.numeric.toApproxNumber(numeric);
        }
      }

      // IRR uses period-0 for values[0]: sum v[k] / (1+r)^k = 0.
      const residual = (r: number): number => {
        const base = 1 + r;
        let sum = 0;
        for (let k = 0; k < values.length; k++) {
          sum += values[k] / Math.pow(base, k);
        }
        return sum;
      };
      const derivative = (r: number): number => {
        const base = 1 + r;
        let sum = 0;
        for (let k = 1; k < values.length; k++) {
          sum += -k * values[k] / Math.pow(base, k + 1);
        }
        return sum;
      };

      const solution = newtonSolve(residual, derivative, guess, {
        maxIter: 20,
        tolerance: 1e-7,
      });
      if (isError(solution)) return solution;
      return toFiniteNumericResult(solution, ctx);
    },
  },
  {
    id: "mirr",
    canonicalName: "MIRR",
    category: "financial",
    localizedNames: {
      en: ["MIRR"],
      fr: ["TRIM"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 3) return new SpreadsheetError(ErrorType.VALUE);

      const valuesResult = evaluate(args[0], ctx);
      if (isError(valuesResult)) return valuesResult;
      const values: number[] = [];
      const collectErr = collectNpvValues(valuesResult, ctx, values);
      if (collectErr) return collectErr;

      const financeResult = evaluate(args[1], ctx);
      if (isError(financeResult)) return financeResult;
      const financeNumeric = coerceToNumeric(financeResult, ctx.numeric);
      if (isError(financeNumeric)) return financeNumeric;
      const financeRate = ctx.numeric.toApproxNumber(financeNumeric);

      const reinvestResult = evaluate(args[2], ctx);
      if (isError(reinvestResult)) return reinvestResult;
      const reinvestNumeric = coerceToNumeric(reinvestResult, ctx.numeric);
      if (isError(reinvestNumeric)) return reinvestNumeric;
      const reinvestRate = ctx.numeric.toApproxNumber(reinvestNumeric);

      const n = values.length;
      let hasPos = false;
      let hasNeg = false;
      for (const v of values) {
        if (v > 0) hasPos = true;
        else if (v < 0) hasNeg = true;
      }
      if (!hasPos || !hasNeg || n < 2) {
        return new SpreadsheetError(ErrorType.DIV0);
      }

      // MIRR = (FV(positives at reinvest, grown to period n-1)
      //         / -PV(negatives at finance, discounted to period 0))^(1/(n-1)) - 1
      let pvNegatives = 0;
      let fvPositives = 0;
      for (let k = 0; k < n; k++) {
        const v = values[k];
        if (v < 0) pvNegatives += v / Math.pow(1 + financeRate, k);
        else if (v > 0) fvPositives += v * Math.pow(1 + reinvestRate, n - 1 - k);
      }
      if (pvNegatives === 0) return new SpreadsheetError(ErrorType.DIV0);
      const ratio = -fvPositives / pvNegatives;
      if (ratio < 0) return new SpreadsheetError(ErrorType.NUM);
      const result = Math.pow(ratio, 1 / (n - 1)) - 1;
      return toFiniteNumericResult(result, ctx);
    },
  },
  {
    id: "xnpv",
    canonicalName: "XNPV",
    category: "financial",
    localizedNames: {
      en: ["XNPV"],
      fr: ["VAN.PAIEMENTS"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 3) return new SpreadsheetError(ErrorType.VALUE);

      const rateResult = evaluate(args[0], ctx);
      if (isError(rateResult)) return rateResult;
      const rateNumeric = coerceToNumeric(rateResult, ctx.numeric);
      if (isError(rateNumeric)) return rateNumeric;
      const rate = ctx.numeric.toApproxNumber(rateNumeric);

      const valuesResult = evaluate(args[1], ctx);
      if (isError(valuesResult)) return valuesResult;
      const values: number[] = [];
      const vErr = collectNumbersStrict(valuesResult, ctx, values);
      if (vErr) return vErr;

      const datesResult = evaluate(args[2], ctx);
      if (isError(datesResult)) return datesResult;
      const dates: number[] = [];
      const dErr = collectNumbersStrict(datesResult, ctx, dates);
      if (dErr) return dErr;

      const result = computeXnpv(rate, values, dates);
      if (isError(result)) return result;
      return toFiniteNumericResult(result, ctx);
    },
  },
  {
    id: "xirr",
    canonicalName: "XIRR",
    category: "financial",
    localizedNames: {
      en: ["XIRR"],
      fr: ["TRI.PAIEMENTS"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length < 2 || args.length > 3) {
        return new SpreadsheetError(ErrorType.VALUE);
      }

      const valuesResult = evaluate(args[0], ctx);
      if (isError(valuesResult)) return valuesResult;
      const values: number[] = [];
      const vErr = collectNumbersStrict(valuesResult, ctx, values);
      if (vErr) return vErr;

      const datesResult = evaluate(args[1], ctx);
      if (isError(datesResult)) return datesResult;
      const dates: number[] = [];
      const dErr = collectNumbersStrict(datesResult, ctx, dates);
      if (dErr) return dErr;

      let guess = 0.1;
      if (args.length === 3) {
        const guessResult = evaluate(args[2], ctx);
        if (isError(guessResult)) return guessResult;
        if (guessResult !== null && guessResult !== "") {
          const numeric = coerceToNumeric(guessResult, ctx.numeric);
          if (isError(numeric)) return numeric;
          guess = ctx.numeric.toApproxNumber(numeric);
        }
      }

      if (values.length !== dates.length || values.length < 1) {
        return new SpreadsheetError(ErrorType.NUM);
      }
      let hasPos = false;
      let hasNeg = false;
      for (const v of values) {
        if (v > 0) hasPos = true;
        else if (v < 0) hasNeg = true;
      }
      if (!hasPos || !hasNeg) return new SpreadsheetError(ErrorType.NUM);

      const baseDate = Math.trunc(dates[0]);
      const dayDeltas: number[] = new Array(dates.length);
      for (let i = 0; i < dates.length; i++) {
        const d = Math.trunc(dates[i]);
        if (d < baseDate) return new SpreadsheetError(ErrorType.NUM);
        dayDeltas[i] = (d - baseDate) / 365;
      }

      const residual = (r: number): number => {
        let sum = 0;
        const base = 1 + r;
        for (let i = 0; i < values.length; i++) {
          sum += values[i] / Math.pow(base, dayDeltas[i]);
        }
        return sum;
      };
      const derivative = (r: number): number => {
        let sum = 0;
        const base = 1 + r;
        for (let i = 0; i < values.length; i++) {
          sum += -dayDeltas[i] * values[i] / Math.pow(base, dayDeltas[i] + 1);
        }
        return sum;
      };

      const solution = newtonSolve(residual, derivative, guess, {
        maxIter: 100,
        tolerance: 1e-7,
      });
      if (isError(solution)) return solution;
      return toFiniteNumericResult(solution, ctx);
    },
  },
  defineVectorizedFinancialTvmFollowOnFunction(
    {
      id: "cumipmt",
      canonicalName: "CUMIPMT",
      category: "financial",
      localizedNames: {
        en: ["CUMIPMT"],
        fr: ["CUMUL.INTER"],
      },
      parameters: [
        { kind: "approx-number" },
        { kind: "approx-number" },
        { kind: "approx-number" },
        { kind: "approx-number" },
        { kind: "approx-number" },
        { kind: "approx-number" },
      ],
    },
    ([rateRaw, nperRaw, pvRaw, startRaw, endRaw, typeRaw], ctx) => {
      const result = cumulativePayment(
        rateRaw as number,
        nperRaw as number,
        pvRaw as number,
        startRaw as number,
        endRaw as number,
        typeRaw as number,
        "interest",
      );
      if (isError(result)) return result;
      return toFiniteNumericResult(result, ctx);
    },
  ),
  defineVectorizedFinancialTvmFollowOnFunction(
    {
      id: "cumprinc",
      canonicalName: "CUMPRINC",
      category: "financial",
      localizedNames: {
        en: ["CUMPRINC"],
        fr: ["CUMUL.PRINCPER"],
      },
      parameters: [
        { kind: "approx-number" },
        { kind: "approx-number" },
        { kind: "approx-number" },
        { kind: "approx-number" },
        { kind: "approx-number" },
        { kind: "approx-number" },
      ],
    },
    ([rateRaw, nperRaw, pvRaw, startRaw, endRaw, typeRaw], ctx) => {
      const result = cumulativePayment(
        rateRaw as number,
        nperRaw as number,
        pvRaw as number,
        startRaw as number,
        endRaw as number,
        typeRaw as number,
        "principal",
      );
      if (isError(result)) return result;
      return toFiniteNumericResult(result, ctx);
    },
  ),
];

/**
 * Collects numbers from a FormulaResult into `out`, matching the `values`/`dates`
 * argument semantics of XNPV/XIRR: range-sourced booleans/blanks/text are skipped
 * silently, cell errors propagate, and direct scalar args coerce.
 */
function collectNumbersStrict(
  result: FormulaResult,
  ctx: FinancialEvalContext,
  out: number[],
): SpreadsheetError | null {
  if (isArrayLikeValue(result)) {
    for (const row of result.values) {
      for (const cell of row) {
        if (isError(cell)) return cell;
        if (cell === null) continue;
        if (typeof cell === "boolean") continue;
        if (typeof cell === "string") continue;
        if (typeof cell === "number" || isNumericValue(cell)) {
          const numeric = coerceScalarToNumeric(cell, ctx.numeric);
          if (isError(numeric)) return numeric;
          out.push(ctx.numeric.toApproxNumber(numeric));
        }
      }
    }
    return null;
  }
  if (isError(result)) return result;
  const scalar = result as CellValue;
  if (scalar === null || scalar === "") return null;
  const numeric = coerceScalarToNumeric(scalar, ctx.numeric);
  if (isError(numeric)) return numeric;
  out.push(ctx.numeric.toApproxNumber(numeric));
  return null;
}

function computeXnpv(
  rate: number,
  values: number[],
  dates: number[],
): number | SpreadsheetError {
  if (values.length !== dates.length || values.length < 1) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  const baseDate = Math.trunc(dates[0]);
  let sum = 0;
  for (let i = 0; i < values.length; i++) {
    const d = Math.trunc(dates[i]);
    if (d < baseDate) return new SpreadsheetError(ErrorType.NUM);
    const exponent = (d - baseDate) / 365;
    sum += values[i] / Math.pow(1 + rate, exponent);
  }
  return sum;
}

function cumulativePayment(
  rate: number,
  nper: number,
  pv: number,
  startPeriod: number,
  endPeriod: number,
  type: number,
  mode: "interest" | "principal",
): number | SpreadsheetError {
  if (type !== 0 && type !== 1) return new SpreadsheetError(ErrorType.NUM);
  if (rate <= 0 || nper <= 0 || pv <= 0) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  const start = Math.trunc(startPeriod);
  const end = Math.trunc(endPeriod);
  if (start < 1 || end < 1 || start > end || end > nper) {
    return new SpreadsheetError(ErrorType.NUM);
  }

  const pmt = computePmt(rate, nper, pv, 0, type);
  if (typeof pmt !== "number") return pmt;

  let sum = 0;
  for (let per = start; per <= end; per++) {
    const ipmt = computeIpmt(rate, per, nper, pv, 0, type);
    if (typeof ipmt !== "number") return ipmt;
    if (mode === "interest") {
      sum += ipmt;
    } else {
      sum += pmt - ipmt;
    }
  }
  return sum;
}
