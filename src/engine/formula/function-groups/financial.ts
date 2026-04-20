import type { CellValue } from "../../core/types";
import type { FormulaFunctionDefinition } from "../function-definition";
import { SpreadsheetError, ErrorType, isError } from "../../core/errors";
import { coerceToNumeric, coerceScalarToNumeric } from "../coercion";
import {
  liftBinary,
  liftQuaternary,
  liftQuinary,
  liftTernary,
  liftUnary,
} from "../array-lifting";
import { isArrayLikeValue, type FormulaResult } from "../reference-value";

type FinancialEvalContext = Parameters<FormulaFunctionDefinition["impl"]>[1];

function getScalarApproxArg(
  value: CellValue,
  ctx: FinancialEvalContext,
): number | SpreadsheetError {
  const numeric = coerceScalarToNumeric(value, ctx.numeric);
  if (isError(numeric)) return numeric;
  return ctx.numeric.toApproxNumber(numeric);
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

function liftUnaryApproxArg(
  value: FormulaResult,
  ctx: FinancialEvalContext,
  mapCell: (value: number) => CellValue,
): FormulaResult {
  return liftUnary(value, (cell) => {
    const approxValue = getScalarApproxArg(cell, ctx);
    if (isError(approxValue)) return approxValue;
    return mapCell(approxValue);
  });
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

function liftQuinaryApproxArgs(
  first: FormulaResult,
  second: FormulaResult,
  third: FormulaResult,
  fourth: FormulaResult,
  fifth: FormulaResult,
  ctx: FinancialEvalContext,
  mapCell: (
    first: number,
    second: number,
    third: number,
    fourth: number,
    fifth: number,
  ) => CellValue,
): FormulaResult {
  return liftQuinary(
    first,
    second,
    third,
    fourth,
    fifth,
    (firstCell, secondCell, thirdCell, fourthCell, fifthCell) => {
      const firstApproxValue = getScalarApproxArg(firstCell, ctx);
      if (isError(firstApproxValue)) return firstApproxValue;
      const secondApproxValue = getScalarApproxArg(secondCell, ctx);
      if (isError(secondApproxValue)) return secondApproxValue;
      const thirdApproxValue = getScalarApproxArg(thirdCell, ctx);
      if (isError(thirdApproxValue)) return thirdApproxValue;
      const fourthApproxValue = getScalarApproxArg(fourthCell, ctx);
      if (isError(fourthApproxValue)) return fourthApproxValue;
      const fifthApproxValue = getScalarApproxArg(fifthCell, ctx);
      if (isError(fifthApproxValue)) return fifthApproxValue;
      return mapCell(
        firstApproxValue,
        secondApproxValue,
        thirdApproxValue,
        fourthApproxValue,
        fifthApproxValue,
      );
    },
  );
}

export const FINANCIAL_FUNCTIONS: FormulaFunctionDefinition[] = [
  {
    id: "pv",
    canonicalName: "PV",
    category: "financial",
    localizedNames: {
      en: ["PV"],
      fr: ["VA"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length < 3 || args.length > 5) {
        return new SpreadsheetError(ErrorType.VALUE);
      }
      const rate = evaluate(args[0], ctx);
      const nper = evaluate(args[1], ctx);
      const pmt = evaluate(args[2], ctx);
      const fv = args.length >= 4 ? evaluate(args[3], ctx) : ctx.numeric.fromNumber(0);
      const type = args.length >= 5 ? evaluate(args[4], ctx) : ctx.numeric.fromNumber(0);

      return liftQuinaryApproxArgs(rate, nper, pmt, fv, type, ctx, (
        rateValue,
        nperValue,
        pmtValue,
        fvValue,
        typeValue,
      ) => {
        const result = rateValue === 0
          ? -pmtValue * nperValue - fvValue
          : -(pmtValue
            * (1 + rateValue * typeValue)
            * ((1 - Math.pow(1 + rateValue, -nperValue)) / rateValue)
            + fvValue * Math.pow(1 + rateValue, -nperValue));
        return toFiniteNumericResult(result, ctx);
      });
    },
  },
  {
    id: "fv",
    canonicalName: "FV",
    category: "financial",
    localizedNames: {
      en: ["FV"],
      fr: ["VC"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length < 3 || args.length > 5) {
        return new SpreadsheetError(ErrorType.VALUE);
      }
      const rate = evaluate(args[0], ctx);
      const nper = evaluate(args[1], ctx);
      const pmt = evaluate(args[2], ctx);
      const pv = args.length >= 4 ? evaluate(args[3], ctx) : ctx.numeric.fromNumber(0);
      const type = args.length >= 5 ? evaluate(args[4], ctx) : ctx.numeric.fromNumber(0);

      return liftQuinaryApproxArgs(rate, nper, pmt, pv, type, ctx, (
        rateValue,
        nperValue,
        pmtValue,
        pvValue,
        typeValue,
      ) => {
        const result = rateValue === 0
          ? -pmtValue * nperValue - pvValue
          : -(pmtValue
            * (1 + rateValue * typeValue)
            * ((Math.pow(1 + rateValue, nperValue) - 1) / rateValue)
            + pvValue * Math.pow(1 + rateValue, nperValue));
        return toFiniteNumericResult(result, ctx);
      });
    },
  },
  {
    id: "pmt",
    canonicalName: "PMT",
    category: "financial",
    localizedNames: {
      en: ["PMT"],
      fr: ["VPM"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length < 3 || args.length > 5) {
        return new SpreadsheetError(ErrorType.VALUE);
      }
      const rate = evaluate(args[0], ctx);
      const nper = evaluate(args[1], ctx);
      const pv = evaluate(args[2], ctx);
      const fv = args.length >= 4 ? evaluate(args[3], ctx) : ctx.numeric.fromNumber(0);
      const type = args.length >= 5 ? evaluate(args[4], ctx) : ctx.numeric.fromNumber(0);

      return liftQuinaryApproxArgs(rate, nper, pv, fv, type, ctx, (
        rateValue,
        nperValue,
        pvValue,
        fvValue,
        typeValue,
      ) => {
        if (rateValue === 0) {
          if (nperValue === 0) return new SpreadsheetError(ErrorType.DIV0);
          return toFiniteNumericResult(-(pvValue + fvValue) / nperValue, ctx);
        }

        const factor = Math.pow(1 + rateValue, nperValue);
        const denom = (1 + rateValue * typeValue) * (factor - 1);
        if (denom === 0) return new SpreadsheetError(ErrorType.DIV0);
        const result = -((pvValue * factor + fvValue) * rateValue) / denom;
        return toFiniteNumericResult(result, ctx);
      });
    },
  },
  {
    id: "nper",
    canonicalName: "NPER",
    category: "financial",
    localizedNames: {
      en: ["NPER"],
      fr: ["NPM"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length < 3 || args.length > 5) {
        return new SpreadsheetError(ErrorType.VALUE);
      }
      const rate = evaluate(args[0], ctx);
      const pmt = evaluate(args[1], ctx);
      const pv = evaluate(args[2], ctx);
      const fv = args.length >= 4 ? evaluate(args[3], ctx) : ctx.numeric.fromNumber(0);
      const type = args.length >= 5 ? evaluate(args[4], ctx) : ctx.numeric.fromNumber(0);

      return liftQuinaryApproxArgs(rate, pmt, pv, fv, type, ctx, (
        rateValue,
        pmtValue,
        pvValue,
        fvValue,
        typeValue,
      ) => {
        if (rateValue === 0) {
          if (pmtValue === 0) return new SpreadsheetError(ErrorType.DIV0);
          return toFiniteNumericResult(-(pvValue + fvValue) / pmtValue, ctx);
        }

        const adjustedPmt = pmtValue * (1 + rateValue * typeValue) / rateValue;
        const numerator = -fvValue + adjustedPmt;
        const denominator = pvValue + adjustedPmt;
        if (denominator === 0 || numerator / denominator <= 0) {
          return new SpreadsheetError(ErrorType.NUM);
        }
        const result = Math.log(numerator / denominator) / Math.log(1 + rateValue);
        return toFiniteNumericResult(result, ctx);
      });
    },
  },
  {
    id: "rri",
    canonicalName: "RRI",
    category: "financial",
    localizedNames: {
      en: ["RRI"],
      fr: ["RRI"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 3) {
        return new SpreadsheetError(ErrorType.VALUE);
      }
      const nper = evaluate(args[0], ctx);
      const pv = evaluate(args[1], ctx);
      const fv = evaluate(args[2], ctx);

      return liftTernaryApproxArgs(nper, pv, fv, ctx, (nperValue, pvValue, fvValue) => {
        if (nperValue <= 0 || pvValue === 0) {
          return new SpreadsheetError(ErrorType.NUM);
        }
        const ratio = fvValue / pvValue;
        if (ratio < 0) {
          return new SpreadsheetError(ErrorType.NUM);
        }

        return toFiniteNumericResult(Math.pow(ratio, 1 / nperValue) - 1, ctx);
      });
    },
  },
  {
    id: "fvschedule",
    canonicalName: "FVSCHEDULE",
    category: "financial",
    localizedNames: {
      en: ["FVSCHEDULE"],
      fr: ["FVSCHEDULE"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 2) {
        return new SpreadsheetError(ErrorType.VALUE);
      }

      const principalResult = evaluate(args[0], ctx);

      // Collect the schedule values
      const scheduleArg = args[1];
      const scheduleResult = evaluate(scheduleArg, ctx);
      if (isError(scheduleResult)) return scheduleResult;

      const rates: number[] = [];

      function collectRates(result: FormulaResult): SpreadsheetError | null {
        if (isArrayLikeValue(result)) {
          for (const row of result.values) {
            for (const cell of row) {
              if (isError(cell)) return cell;
              if (cell === null || cell === "") continue;
              const numeric = coerceScalarToNumeric(cell, ctx.numeric);
              if (isError(numeric)) return numeric;
              rates.push(ctx.numeric.toApproxNumber(numeric));
            }
          }
          return null;
        }
        if (scheduleResult === null || scheduleResult === "") return null;
        const numeric = coerceToNumeric(scheduleResult, ctx.numeric);
        if (isError(numeric)) return numeric;
        rates.push(ctx.numeric.toApproxNumber(numeric));
        return null;
      }

      const err = collectRates(scheduleResult);
      if (err) return err;

      const growthFactor = rates.reduce((product, rate) => product * (1 + rate), 1);
      return liftUnaryApproxArg(principalResult, ctx, (principalValue) =>
        toFiniteNumericResult(principalValue * growthFactor, ctx));
    },
  },
  {
    id: "sln",
    canonicalName: "SLN",
    category: "financial",
    localizedNames: {
      en: ["SLN"],
      fr: ["AMORLIN"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 3) {
        return new SpreadsheetError(ErrorType.VALUE);
      }
      const cost = evaluate(args[0], ctx);
      const salvage = evaluate(args[1], ctx);
      const life = evaluate(args[2], ctx);

      return liftTernaryApproxArgs(cost, salvage, life, ctx, (costValue, salvageValue, lifeValue) => {
        if (lifeValue === 0) {
          return new SpreadsheetError(ErrorType.DIV0);
        }

        return toFiniteNumericResult((costValue - salvageValue) / lifeValue, ctx);
      });
    },
  },
  {
    id: "syd",
    canonicalName: "SYD",
    category: "financial",
    localizedNames: {
      en: ["SYD"],
      fr: ["SYD"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 4) {
        return new SpreadsheetError(ErrorType.VALUE);
      }
      const cost = evaluate(args[0], ctx);
      const salvage = evaluate(args[1], ctx);
      const life = evaluate(args[2], ctx);
      const per = evaluate(args[3], ctx);

      return liftQuaternaryApproxArgs(
        cost,
        salvage,
        life,
        per,
        ctx,
        (costValue, salvageValue, lifeValue, periodValue) => {
          if (lifeValue <= 0 || periodValue < 1 || periodValue > lifeValue) {
            return new SpreadsheetError(ErrorType.NUM);
          }

          const denom = (lifeValue * (lifeValue + 1)) / 2;
          const result = ((costValue - salvageValue) * (lifeValue - periodValue + 1)) / denom;
          return toFiniteNumericResult(result, ctx);
        },
      );
    },
  },
  {
    id: "dollarde",
    canonicalName: "DOLLARDE",
    category: "financial",
    localizedNames: {
      en: ["DOLLARDE"],
      fr: ["CTRAV"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 2) {
        return new SpreadsheetError(ErrorType.VALUE);
      }
      const fractionalDollar = evaluate(args[0], ctx);
      const fractionRaw = evaluate(args[1], ctx);

      return liftBinaryApproxArgs(
        fractionalDollar,
        fractionRaw,
        ctx,
        (fractionalDollarValue, fractionValue) => {
          const n = Math.floor(fractionValue);
          if (n < 0) return new SpreadsheetError(ErrorType.NUM);
          if (n === 0) return new SpreadsheetError(ErrorType.DIV0);

          const intPart = Math.trunc(fractionalDollarValue);
          const fracPart = fractionalDollarValue - intPart;

          // Number of digits needed: floor(log10(n)) + 1
          const d = Math.floor(Math.log10(n)) + 1;
          const scale = Math.pow(10, d);
          const numerator = Math.round(fracPart * scale);
          const result = intPart + numerator / n;

          return toFiniteNumericResult(result, ctx);
        },
      );
    },
  },
  {
    id: "dollarfr",
    canonicalName: "DOLLARFR",
    category: "financial",
    localizedNames: {
      en: ["DOLLARFR"],
      fr: ["FRACLIGNE"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length !== 2) {
        return new SpreadsheetError(ErrorType.VALUE);
      }
      const decimalDollar = evaluate(args[0], ctx);
      const fractionRaw = evaluate(args[1], ctx);

      return liftBinaryApproxArgs(decimalDollar, fractionRaw, ctx, (decimalDollarValue, fractionValue) => {
        const n = Math.floor(fractionValue);
        if (n < 0) return new SpreadsheetError(ErrorType.NUM);
        if (n === 0) return new SpreadsheetError(ErrorType.DIV0);

        const intPart = Math.trunc(decimalDollarValue);
        const fracPart = decimalDollarValue - intPart;

        // Number of digits needed: floor(log10(n)) + 1
        const d = Math.floor(Math.log10(n)) + 1;
        const scale = Math.pow(10, d);
        const numerator = fracPart * n;
        const result = intPart + numerator / scale;

        return toFiniteNumericResult(result, ctx);
      });
    },
  },
];
