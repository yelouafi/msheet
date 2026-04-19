import type { ASTNode } from "../ast";
import type { FormulaFunctionDefinition } from "../function-definition";
import { SpreadsheetError, ErrorType, isError } from "../../core/errors";
import { coerceToNumeric, coerceScalarToNumeric } from "../coercion";
import type { EvalContext } from "../evaluator";
import { isArrayLikeValue, type FormulaResult } from "../reference-value";

function getApproxArg(
  args: Parameters<FormulaFunctionDefinition["impl"]>[0],
  index: number,
  ctx: Parameters<FormulaFunctionDefinition["impl"]>[1],
  evaluate: Parameters<FormulaFunctionDefinition["impl"]>[2],
): number | SpreadsheetError {
  const value = evaluate(args[index], ctx);
  if (isError(value)) return value;
  const numeric = coerceToNumeric(value, ctx.numeric);
  if (isError(numeric)) return numeric;
  return ctx.numeric.toApproxNumber(numeric);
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
      const rate = getApproxArg(args, 0, ctx, evaluate);
      if (isError(rate)) return rate;
      const nper = getApproxArg(args, 1, ctx, evaluate);
      if (isError(nper)) return nper;
      const pmt = getApproxArg(args, 2, ctx, evaluate);
      if (isError(pmt)) return pmt;

      let fv = 0;
      if (args.length >= 4) {
        const fvVal = getApproxArg(args, 3, ctx, evaluate);
        if (isError(fvVal)) return fvVal;
        fv = fvVal;
      }

      let type = 0;
      if (args.length >= 5) {
        const typeVal = getApproxArg(args, 4, ctx, evaluate);
        if (isError(typeVal)) return typeVal;
        type = typeVal;
      }

      let result: number;
      if (rate === 0) {
        result = -pmt * nper - fv;
      } else {
        const factor = Math.pow(1 + rate, -nper);
        result = -(pmt * (1 + rate * type) * ((1 - factor) / rate) + fv * factor);
      }

      if (!Number.isFinite(result)) {
        return new SpreadsheetError(ErrorType.NUM);
      }
      return ctx.numeric.fromNumber(result);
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
      const rate = getApproxArg(args, 0, ctx, evaluate);
      if (isError(rate)) return rate;
      const nper = getApproxArg(args, 1, ctx, evaluate);
      if (isError(nper)) return nper;
      const pmt = getApproxArg(args, 2, ctx, evaluate);
      if (isError(pmt)) return pmt;

      let pv = 0;
      if (args.length >= 4) {
        const pvVal = getApproxArg(args, 3, ctx, evaluate);
        if (isError(pvVal)) return pvVal;
        pv = pvVal;
      }

      let type = 0;
      if (args.length >= 5) {
        const typeVal = getApproxArg(args, 4, ctx, evaluate);
        if (isError(typeVal)) return typeVal;
        type = typeVal;
      }

      let result: number;
      if (rate === 0) {
        result = -pmt * nper - pv;
      } else {
        const factor = Math.pow(1 + rate, nper);
        result = -(pmt * (1 + rate * type) * ((factor - 1) / rate) + pv * factor);
      }

      if (!Number.isFinite(result)) {
        return new SpreadsheetError(ErrorType.NUM);
      }
      return ctx.numeric.fromNumber(result);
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
      const rate = getApproxArg(args, 0, ctx, evaluate);
      if (isError(rate)) return rate;
      const nper = getApproxArg(args, 1, ctx, evaluate);
      if (isError(nper)) return nper;
      const pv = getApproxArg(args, 2, ctx, evaluate);
      if (isError(pv)) return pv;

      let fv = 0;
      if (args.length >= 4) {
        const fvVal = getApproxArg(args, 3, ctx, evaluate);
        if (isError(fvVal)) return fvVal;
        fv = fvVal;
      }

      let type = 0;
      if (args.length >= 5) {
        const typeVal = getApproxArg(args, 4, ctx, evaluate);
        if (isError(typeVal)) return typeVal;
        type = typeVal;
      }

      let result: number;
      if (rate === 0) {
        if (nper === 0) return new SpreadsheetError(ErrorType.DIV0);
        result = -(pv + fv) / nper;
      } else {
        const factor = Math.pow(1 + rate, nper);
        const denom = (1 + rate * type) * (factor - 1);
        if (denom === 0) return new SpreadsheetError(ErrorType.DIV0);
        result = -(pv * factor + fv) * rate / denom;
      }

      if (!Number.isFinite(result)) {
        return new SpreadsheetError(ErrorType.NUM);
      }
      return ctx.numeric.fromNumber(result);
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
      const rate = getApproxArg(args, 0, ctx, evaluate);
      if (isError(rate)) return rate;
      const pmt = getApproxArg(args, 1, ctx, evaluate);
      if (isError(pmt)) return pmt;
      const pv = getApproxArg(args, 2, ctx, evaluate);
      if (isError(pv)) return pv;

      let fv = 0;
      if (args.length >= 4) {
        const fvVal = getApproxArg(args, 3, ctx, evaluate);
        if (isError(fvVal)) return fvVal;
        fv = fvVal;
      }

      let type = 0;
      if (args.length >= 5) {
        const typeVal = getApproxArg(args, 4, ctx, evaluate);
        if (isError(typeVal)) return typeVal;
        type = typeVal;
      }

      let result: number;
      if (rate === 0) {
        if (pmt === 0) return new SpreadsheetError(ErrorType.DIV0);
        result = -(pv + fv) / pmt;
      } else {
        const adjustedPmt = pmt * (1 + rate * type) / rate;
        const numerator = -fv + adjustedPmt;
        const denominator = pv + adjustedPmt;
        if (denominator === 0 || numerator / denominator <= 0) {
          return new SpreadsheetError(ErrorType.NUM);
        }
        result = Math.log(numerator / denominator) / Math.log(1 + rate);
      }

      if (!Number.isFinite(result)) {
        return new SpreadsheetError(ErrorType.NUM);
      }
      return ctx.numeric.fromNumber(result);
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
      const nper = getApproxArg(args, 0, ctx, evaluate);
      if (isError(nper)) return nper;
      const pv = getApproxArg(args, 1, ctx, evaluate);
      if (isError(pv)) return pv;
      const fv = getApproxArg(args, 2, ctx, evaluate);
      if (isError(fv)) return fv;

      if (nper <= 0 || pv === 0) {
        return new SpreadsheetError(ErrorType.NUM);
      }
      const ratio = fv / pv;
      if (ratio < 0) {
        return new SpreadsheetError(ErrorType.NUM);
      }

      const result = Math.pow(ratio, 1 / nper) - 1;
      if (!Number.isFinite(result)) {
        return new SpreadsheetError(ErrorType.NUM);
      }
      return ctx.numeric.fromNumber(result);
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

      const principalVal = getApproxArg(args, 0, ctx, evaluate);
      if (isError(principalVal)) return principalVal;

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

      let result = principalVal;
      for (const rate of rates) {
        result *= 1 + rate;
      }

      if (!Number.isFinite(result)) {
        return new SpreadsheetError(ErrorType.NUM);
      }
      return ctx.numeric.fromNumber(result);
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
      const cost = getApproxArg(args, 0, ctx, evaluate);
      if (isError(cost)) return cost;
      const salvage = getApproxArg(args, 1, ctx, evaluate);
      if (isError(salvage)) return salvage;
      const life = getApproxArg(args, 2, ctx, evaluate);
      if (isError(life)) return life;

      if (life === 0) {
        return new SpreadsheetError(ErrorType.DIV0);
      }

      const result = (cost - salvage) / life;
      if (!Number.isFinite(result)) {
        return new SpreadsheetError(ErrorType.NUM);
      }
      return ctx.numeric.fromNumber(result);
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
      const cost = getApproxArg(args, 0, ctx, evaluate);
      if (isError(cost)) return cost;
      const salvage = getApproxArg(args, 1, ctx, evaluate);
      if (isError(salvage)) return salvage;
      const life = getApproxArg(args, 2, ctx, evaluate);
      if (isError(life)) return life;
      const per = getApproxArg(args, 3, ctx, evaluate);
      if (isError(per)) return per;

      if (life <= 0 || per <= 0 || per > life) {
        return new SpreadsheetError(ErrorType.NUM);
      }

      const denom = (life * (life + 1)) / 2;
      const result = ((cost - salvage) * (life - per + 1)) / denom;
      if (!Number.isFinite(result)) {
        return new SpreadsheetError(ErrorType.NUM);
      }
      return ctx.numeric.fromNumber(result);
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
      const fractionalDollar = getApproxArg(args, 0, ctx, evaluate);
      if (isError(fractionalDollar)) return fractionalDollar;
      const fractionRaw = getApproxArg(args, 1, ctx, evaluate);
      if (isError(fractionRaw)) return fractionRaw;

      const n = Math.floor(fractionRaw);
      if (n < 0) return new SpreadsheetError(ErrorType.NUM);
      if (n === 0) return new SpreadsheetError(ErrorType.DIV0);

      const intPart = Math.trunc(fractionalDollar);
      const fracPart = fractionalDollar - intPart;

      // Number of digits needed: floor(log10(n)) + 1
      const d = Math.floor(Math.log10(n)) + 1;
      const scale = Math.pow(10, d);
      const numerator = Math.round(fracPart * scale);
      const result = intPart + numerator / n;

      if (!Number.isFinite(result)) {
        return new SpreadsheetError(ErrorType.NUM);
      }
      return ctx.numeric.fromNumber(result);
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
      const decimalDollar = getApproxArg(args, 0, ctx, evaluate);
      if (isError(decimalDollar)) return decimalDollar;
      const fractionRaw = getApproxArg(args, 1, ctx, evaluate);
      if (isError(fractionRaw)) return fractionRaw;

      const n = Math.floor(fractionRaw);
      if (n < 0) return new SpreadsheetError(ErrorType.NUM);
      if (n === 0) return new SpreadsheetError(ErrorType.DIV0);

      const intPart = Math.trunc(decimalDollar);
      const fracPart = decimalDollar - intPart;

      // Number of digits needed: floor(log10(n)) + 1
      const d = Math.floor(Math.log10(n)) + 1;
      const scale = Math.pow(10, d);
      const numerator = fracPart * n;
      const result = intPart + numerator / scale;

      if (!Number.isFinite(result)) {
        return new SpreadsheetError(ErrorType.NUM);
      }
      return ctx.numeric.fromNumber(result);
    },
  },
];
