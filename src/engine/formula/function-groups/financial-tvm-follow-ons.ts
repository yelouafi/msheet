import type { CellValue } from "../../core/types";
import type { FormulaFunctionDefinition } from "../function-definition";
import { SpreadsheetError, ErrorType, isError } from "../../core/errors";
import { coerceToNumeric, coerceScalarToNumeric } from "../coercion";
import {
  createLiftedArrayValue,
  liftBinary,
  liftQuaternary,
  liftTernary,
  resolveArrayLiftShape,
} from "../array-lifting";
import { isArrayLikeValue, type FormulaResult } from "../reference-value";
import { isNumericValue } from "../../numeric";

type FinancialEvalContext = Parameters<FormulaFunctionDefinition["impl"]>[1];

function getScalarApproxArg(
  value: CellValue,
  ctx: FinancialEvalContext,
): number | SpreadsheetError {
  const numeric = coerceScalarToNumeric(value, ctx.numeric);
  if (isError(numeric)) return numeric;
  return ctx.numeric.toApproxNumber(numeric);
}

// Strict numeric coercion for functions MS documents as rejecting nonnumeric
// inputs (EFFECT, NOMINAL, PDURATION). Booleans and text → #VALUE!.
function getStrictScalarApproxArg(
  value: CellValue,
  ctx: FinancialEvalContext,
): number | SpreadsheetError {
  if (isError(value)) return value;
  if (typeof value === "boolean" || typeof value === "string") {
    return new SpreadsheetError(ErrorType.VALUE);
  }
  const numeric = coerceScalarToNumeric(value, ctx.numeric);
  if (isError(numeric)) return numeric;
  return ctx.numeric.toApproxNumber(numeric);
}

function liftBinaryStrictApproxArgs(
  first: FormulaResult,
  second: FormulaResult,
  ctx: FinancialEvalContext,
  mapCell: (first: number, second: number) => CellValue,
): FormulaResult {
  return liftBinary(first, second, (firstCell, secondCell) => {
    const firstApproxValue = getStrictScalarApproxArg(firstCell, ctx);
    if (isError(firstApproxValue)) return firstApproxValue;
    const secondApproxValue = getStrictScalarApproxArg(secondCell, ctx);
    if (isError(secondApproxValue)) return secondApproxValue;
    return mapCell(firstApproxValue, secondApproxValue);
  });
}

function liftTernaryStrictApproxArgs(
  first: FormulaResult,
  second: FormulaResult,
  third: FormulaResult,
  ctx: FinancialEvalContext,
  mapCell: (first: number, second: number, third: number) => CellValue,
): FormulaResult {
  return liftTernary(first, second, third, (firstCell, secondCell, thirdCell) => {
    const firstApproxValue = getStrictScalarApproxArg(firstCell, ctx);
    if (isError(firstApproxValue)) return firstApproxValue;
    const secondApproxValue = getStrictScalarApproxArg(secondCell, ctx);
    if (isError(secondApproxValue)) return secondApproxValue;
    const thirdApproxValue = getStrictScalarApproxArg(thirdCell, ctx);
    if (isError(thirdApproxValue)) return thirdApproxValue;
    return mapCell(firstApproxValue, secondApproxValue, thirdApproxValue);
  });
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

function liftBinaryApproxArgs(
  first: FormulaResult,
  second: FormulaResult,
  ctx: FinancialEvalContext,
  mapCell: (first: number, second: number) => CellValue,
): FormulaResult {
  return liftBinary(first, second, (firstCell, secondCell) => {
    const firstApproxValue = getScalarApproxArg(firstCell, ctx);
    if (isError(firstApproxValue)) return firstApproxValue;
    const secondApproxValue = getScalarApproxArg(secondCell, ctx);
    if (isError(secondApproxValue)) return secondApproxValue;
    return mapCell(firstApproxValue, secondApproxValue);
  });
}

function liftTernaryApproxArgs(
  first: FormulaResult,
  second: FormulaResult,
  third: FormulaResult,
  ctx: FinancialEvalContext,
  mapCell: (first: number, second: number, third: number) => CellValue,
): FormulaResult {
  return liftTernary(first, second, third, (firstCell, secondCell, thirdCell) => {
    const firstApproxValue = getScalarApproxArg(firstCell, ctx);
    if (isError(firstApproxValue)) return firstApproxValue;
    const secondApproxValue = getScalarApproxArg(secondCell, ctx);
    if (isError(secondApproxValue)) return secondApproxValue;
    const thirdApproxValue = getScalarApproxArg(thirdCell, ctx);
    if (isError(thirdApproxValue)) return thirdApproxValue;
    return mapCell(firstApproxValue, secondApproxValue, thirdApproxValue);
  });
}

function liftQuaternaryApproxArgs(
  first: FormulaResult,
  second: FormulaResult,
  third: FormulaResult,
  fourth: FormulaResult,
  ctx: FinancialEvalContext,
  mapCell: (first: number, second: number, third: number, fourth: number) => CellValue,
): FormulaResult {
  return liftQuaternary(
    first,
    second,
    third,
    fourth,
    (firstCell, secondCell, thirdCell, fourthCell) => {
      const firstApproxValue = getScalarApproxArg(firstCell, ctx);
      if (isError(firstApproxValue)) return firstApproxValue;
      const secondApproxValue = getScalarApproxArg(secondCell, ctx);
      if (isError(secondApproxValue)) return secondApproxValue;
      const thirdApproxValue = getScalarApproxArg(thirdCell, ctx);
      if (isError(thirdApproxValue)) return thirdApproxValue;
      const fourthApproxValue = getScalarApproxArg(fourthCell, ctx);
      if (isError(fourthApproxValue)) return fourthApproxValue;
      return mapCell(
        firstApproxValue,
        secondApproxValue,
        thirdApproxValue,
        fourthApproxValue,
      );
    },
  );
}

/**
 * Lift a senary (6-argument) computation over approx-number arguments.
 * `liftSenary` isn't provided by array-lifting; we implement it here by mirroring
 * the shape-resolution + broadcasting pattern used by the other lifts.
 */
function liftSenaryApproxArgs(
  first: FormulaResult,
  second: FormulaResult,
  third: FormulaResult,
  fourth: FormulaResult,
  fifth: FormulaResult,
  sixth: FormulaResult,
  ctx: FinancialEvalContext,
  mapCell: (
    first: number,
    second: number,
    third: number,
    fourth: number,
    fifth: number,
    sixth: number,
  ) => CellValue,
): FormulaResult {
  const args = [first, second, third, fourth, fifth, sixth];
  const shape = resolveArrayLiftShape(args);
  if (isError(shape)) return shape;

  const invokeAt = (rowIndex: number, colIndex: number): CellValue => {
    const cells = args.map((arg) =>
      isArrayLikeValue(arg)
        ? arg.values[rowIndex]?.[colIndex] ?? null
        : (arg as CellValue),
    );
    for (const cell of cells) {
      if (isError(cell)) return cell;
    }
    const nums: number[] = [];
    for (const cell of cells) {
      const approx = getScalarApproxArg(cell, ctx);
      if (isError(approx)) return approx;
      nums.push(approx);
    }
    return mapCell(nums[0], nums[1], nums[2], nums[3], nums[4], nums[5]);
  };

  if (shape === null) {
    return invokeAt(0, 0);
  }

  return createLiftedArrayValue(shape, ({ rowIndex, colIndex }) =>
    invokeAt(rowIndex, colIndex),
  );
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
  {
    id: "ppmt",
    canonicalName: "PPMT",
    category: "financial",
    localizedNames: {
      en: ["PPMT"],
      fr: ["PRINCPER"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length < 4 || args.length > 6) {
        return new SpreadsheetError(ErrorType.VALUE);
      }
      const rate = evaluate(args[0], ctx);
      const per = evaluate(args[1], ctx);
      const nper = evaluate(args[2], ctx);
      const pv = evaluate(args[3], ctx);
      const fv = args.length >= 5 ? evaluate(args[4], ctx) : ctx.numeric.fromNumber(0);
      const type = args.length >= 6 ? evaluate(args[5], ctx) : ctx.numeric.fromNumber(0);

      return liftSenaryApproxArgs(
        rate,
        per,
        nper,
        pv,
        fv,
        type,
        ctx,
        (rateValue, perValue, nperValue, pvValue, fvValue, typeValue) => {
          if (perValue < 1 || perValue > nperValue) {
            return new SpreadsheetError(ErrorType.NUM);
          }
          const pmt = computePmt(rateValue, nperValue, pvValue, fvValue, typeValue);
          if (typeof pmt !== "number") return pmt;
          const ipmt = computeIpmt(
            rateValue,
            perValue,
            nperValue,
            pvValue,
            fvValue,
            typeValue,
          );
          if (typeof ipmt !== "number") return ipmt;
          return toFiniteNumericResult(pmt - ipmt, ctx);
        },
      );
    },
  },
  {
    id: "ipmt",
    canonicalName: "IPMT",
    category: "financial",
    localizedNames: {
      en: ["IPMT"],
      fr: ["INTPER"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length < 4 || args.length > 6) {
        return new SpreadsheetError(ErrorType.VALUE);
      }
      const rate = evaluate(args[0], ctx);
      const per = evaluate(args[1], ctx);
      const nper = evaluate(args[2], ctx);
      const pv = evaluate(args[3], ctx);
      const fv = args.length >= 5 ? evaluate(args[4], ctx) : ctx.numeric.fromNumber(0);
      const type = args.length >= 6 ? evaluate(args[5], ctx) : ctx.numeric.fromNumber(0);

      return liftSenaryApproxArgs(
        rate,
        per,
        nper,
        pv,
        fv,
        type,
        ctx,
        (rateValue, perValue, nperValue, pvValue, fvValue, typeValue) => {
          const result = computeIpmt(
            rateValue,
            perValue,
            nperValue,
            pvValue,
            fvValue,
            typeValue,
          );
          if (typeof result !== "number") return result;
          return toFiniteNumericResult(result, ctx);
        },
      );
    },
  },
  {
    id: "ispmt",
    canonicalName: "ISPMT",
    category: "financial",
    localizedNames: {
      en: ["ISPMT"],
      fr: ["ISPMT"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 4) {
        return new SpreadsheetError(ErrorType.VALUE);
      }
      const rate = evaluate(args[0], ctx);
      const per = evaluate(args[1], ctx);
      const nper = evaluate(args[2], ctx);
      const pv = evaluate(args[3], ctx);

      return liftQuaternaryApproxArgs(
        rate,
        per,
        nper,
        pv,
        ctx,
        (rateValue, perValue, nperValue, pvValue) => {
          if (nperValue === 0) {
            return new SpreadsheetError(ErrorType.DIV0);
          }
          if (perValue < 1 || perValue > nperValue) {
            return new SpreadsheetError(ErrorType.NUM);
          }
          const result = -pvValue * rateValue * (1 - perValue / nperValue);
          return toFiniteNumericResult(result, ctx);
        },
      );
    },
  },
  {
    id: "effect",
    canonicalName: "EFFECT",
    category: "financial",
    localizedNames: {
      en: ["EFFECT"],
      fr: ["TAUX.EFFECTIF"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 2) {
        return new SpreadsheetError(ErrorType.VALUE);
      }
      const nominal = evaluate(args[0], ctx);
      const npery = evaluate(args[1], ctx);

      return liftBinaryStrictApproxArgs(nominal, npery, ctx, (nominalValue, nperyRaw) => {
        const npery = Math.floor(nperyRaw);
        if (nominalValue <= 0 || npery < 1) {
          return new SpreadsheetError(ErrorType.NUM);
        }
        const result = Math.pow(1 + nominalValue / npery, npery) - 1;
        return toFiniteNumericResult(result, ctx);
      });
    },
  },
  {
    id: "nominal",
    canonicalName: "NOMINAL",
    category: "financial",
    localizedNames: {
      en: ["NOMINAL"],
      fr: ["TAUX.NOMINAL"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 2) {
        return new SpreadsheetError(ErrorType.VALUE);
      }
      const effect = evaluate(args[0], ctx);
      const npery = evaluate(args[1], ctx);

      return liftBinaryStrictApproxArgs(effect, npery, ctx, (effectValue, nperyRaw) => {
        const npery = Math.floor(nperyRaw);
        if (effectValue <= 0 || npery < 1) {
          return new SpreadsheetError(ErrorType.NUM);
        }
        const result = (Math.pow(1 + effectValue, 1 / npery) - 1) * npery;
        return toFiniteNumericResult(result, ctx);
      });
    },
  },
  {
    id: "pduration",
    canonicalName: "PDURATION",
    category: "financial",
    localizedNames: {
      en: ["PDURATION"],
      fr: ["PDURATION"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 3) {
        return new SpreadsheetError(ErrorType.VALUE);
      }
      const rate = evaluate(args[0], ctx);
      const pv = evaluate(args[1], ctx);
      const fv = evaluate(args[2], ctx);

      return liftTernaryStrictApproxArgs(rate, pv, fv, ctx, (rateValue, pvValue, fvValue) => {
        if (rateValue <= 0 || pvValue <= 0 || fvValue <= 0) {
          return new SpreadsheetError(ErrorType.NUM);
        }
        const result = Math.log(fvValue / pvValue) / Math.log(1 + rateValue);
        return toFiniteNumericResult(result, ctx);
      });
    },
  },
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
];
