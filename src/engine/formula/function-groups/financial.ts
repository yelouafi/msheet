import type { CellValue } from "../../core/types";
import type {
  FormulaFunctionDefinition,
  FormulaFunctionParameter,
} from "../function-definition";
import { SpreadsheetError, ErrorType, isError } from "../../core/errors";
import { coerceToNumeric, coerceScalarToNumeric } from "../coercion";
import {
  liftUnary,
} from "../array-lifting";
import { isArrayLikeValue, type FormulaResult } from "../reference-value";
import {
  createVectorizedFunctionImplementation,
  type VectorizedFormulaFunctionArgument,
} from "../function-runner";

type FinancialEvalContext = Parameters<FormulaFunctionDefinition["impl"]>[1];
type FinancialFunctionBase = Omit<FormulaFunctionDefinition, "impl" | "parameters">;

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

function defineVectorizedFinancialFunction(
  definition: FinancialFunctionBase & {
    parameters?: readonly FormulaFunctionParameter[];
    propagateErrors?: boolean;
  },
  implementation: (
    args: readonly VectorizedFormulaFunctionArgument[],
    ctx: FinancialEvalContext,
  ) => CellValue,
): FormulaFunctionDefinition {
  const { parameters = [], propagateErrors, ...baseDefinition } = definition;
  return {
    ...baseDefinition,
    parameters,
    impl: createVectorizedFunctionImplementation({
      parameters,
      propagateErrors,
      implementation: (args, ctx) => implementation(args, ctx as FinancialEvalContext),
    }),
  };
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

export const FINANCIAL_FUNCTIONS: FormulaFunctionDefinition[] = [
  defineVectorizedFinancialFunction(
    {
      id: "pv",
      canonicalName: "PV",
      category: "financial",
      localizedNames: {
        en: ["PV"],
        fr: ["VA"],
      },
      parameters: [
        { kind: "approx-number" },
        { kind: "approx-number" },
        { kind: "approx-number" },
        { kind: "approx-number", optional: true, defaultValue: 0 },
        { kind: "approx-number", optional: true, defaultValue: 0 },
      ],
    },
    ([rate, nper, pmt, fv, type], ctx) => {
      const result = rate === 0
        ? -(pmt as number) * (nper as number) - (fv as number)
        : -((pmt as number)
          * (1 + (rate as number) * (type as number))
          * ((1 - Math.pow(1 + (rate as number), -(nper as number))) / (rate as number))
          + (fv as number) * Math.pow(1 + (rate as number), -(nper as number)));
      return toFiniteNumericResult(result, ctx);
    },
  ),
  defineVectorizedFinancialFunction(
    {
      id: "fv",
      canonicalName: "FV",
      category: "financial",
      localizedNames: {
        en: ["FV"],
        fr: ["VC"],
      },
      parameters: [
        { kind: "approx-number" },
        { kind: "approx-number" },
        { kind: "approx-number" },
        { kind: "approx-number", optional: true, defaultValue: 0 },
        { kind: "approx-number", optional: true, defaultValue: 0 },
      ],
    },
    ([rate, nper, pmt, pv, type], ctx) => {
      const result = rate === 0
        ? -(pmt as number) * (nper as number) - (pv as number)
        : -((pmt as number)
          * (1 + (rate as number) * (type as number))
          * ((Math.pow(1 + (rate as number), nper as number) - 1) / (rate as number))
          + (pv as number) * Math.pow(1 + (rate as number), nper as number));
      return toFiniteNumericResult(result, ctx);
    },
  ),
  defineVectorizedFinancialFunction(
    {
      id: "pmt",
      canonicalName: "PMT",
      category: "financial",
      localizedNames: {
        en: ["PMT"],
        fr: ["VPM"],
      },
      parameters: [
        { kind: "approx-number" },
        { kind: "approx-number" },
        { kind: "approx-number" },
        { kind: "approx-number", optional: true, defaultValue: 0 },
        { kind: "approx-number", optional: true, defaultValue: 0 },
      ],
    },
    ([rate, nper, pv, fv, type], ctx) => {
      if (rate === 0) {
        if (nper === 0) return new SpreadsheetError(ErrorType.DIV0);
        return toFiniteNumericResult(-((pv as number) + (fv as number)) / (nper as number), ctx);
      }

      const factor = Math.pow(1 + (rate as number), nper as number);
      const denom = (1 + (rate as number) * (type as number)) * (factor - 1);
      if (denom === 0) return new SpreadsheetError(ErrorType.DIV0);
      const result = -(((pv as number) * factor + (fv as number)) * (rate as number)) / denom;
      return toFiniteNumericResult(result, ctx);
    },
  ),
  defineVectorizedFinancialFunction(
    {
      id: "nper",
      canonicalName: "NPER",
      category: "financial",
      localizedNames: {
        en: ["NPER"],
        fr: ["NPM"],
      },
      parameters: [
        { kind: "approx-number" },
        { kind: "approx-number" },
        { kind: "approx-number" },
        { kind: "approx-number", optional: true, defaultValue: 0 },
        { kind: "approx-number", optional: true, defaultValue: 0 },
      ],
    },
    ([rate, pmt, pv, fv, type], ctx) => {
      if (rate === 0) {
        if (pmt === 0) return new SpreadsheetError(ErrorType.DIV0);
        return toFiniteNumericResult(-((pv as number) + (fv as number)) / (pmt as number), ctx);
      }

      const adjustedPmt = (pmt as number) * (1 + (rate as number) * (type as number)) / (rate as number);
      const numerator = -(fv as number) + adjustedPmt;
      const denominator = (pv as number) + adjustedPmt;
      if (denominator === 0 || numerator / denominator <= 0) {
        return new SpreadsheetError(ErrorType.NUM);
      }
      const result = Math.log(numerator / denominator) / Math.log(1 + (rate as number));
      return toFiniteNumericResult(result, ctx);
    },
  ),
  defineVectorizedFinancialFunction(
    {
      id: "rri",
      canonicalName: "RRI",
      category: "financial",
      localizedNames: {
        en: ["RRI"],
        fr: ["RRI"],
      },
      parameters: [
        { kind: "approx-number" },
        { kind: "approx-number" },
        { kind: "approx-number" },
      ],
    },
    ([nper, pv, fv], ctx) => {
      if ((nper as number) <= 0 || (pv as number) === 0) {
        return new SpreadsheetError(ErrorType.NUM);
      }
      const ratio = (fv as number) / (pv as number);
      if (ratio < 0) {
        return new SpreadsheetError(ErrorType.NUM);
      }

      return toFiniteNumericResult(Math.pow(ratio, 1 / (nper as number)) - 1, ctx);
    },
  ),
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

      // Collect the schedule values once; only the principal is vectorized.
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
  defineVectorizedFinancialFunction(
    {
      id: "sln",
      canonicalName: "SLN",
      category: "financial",
      localizedNames: {
        en: ["SLN"],
        fr: ["AMORLIN"],
      },
      parameters: [
        { kind: "approx-number" },
        { kind: "approx-number" },
        { kind: "approx-number" },
      ],
    },
    ([cost, salvage, life], ctx) => {
      if (life === 0) {
        return new SpreadsheetError(ErrorType.DIV0);
      }

      return toFiniteNumericResult(((cost as number) - (salvage as number)) / (life as number), ctx);
    },
  ),
  defineVectorizedFinancialFunction(
    {
      id: "syd",
      canonicalName: "SYD",
      category: "financial",
      localizedNames: {
        en: ["SYD"],
        fr: ["SYD"],
      },
      parameters: [
        { kind: "approx-number" },
        { kind: "approx-number" },
        { kind: "approx-number" },
        { kind: "approx-number" },
      ],
    },
    ([cost, salvage, life, period], ctx) => {
      if ((life as number) <= 0 || (period as number) < 1 || (period as number) > (life as number)) {
        return new SpreadsheetError(ErrorType.NUM);
      }

      const denom = ((life as number) * ((life as number) + 1)) / 2;
      const result = (((cost as number) - (salvage as number)) * ((life as number) - (period as number) + 1)) / denom;
      return toFiniteNumericResult(result, ctx);
    },
  ),
  defineVectorizedFinancialFunction(
    {
      id: "dollarde",
      canonicalName: "DOLLARDE",
      category: "financial",
      localizedNames: {
        en: ["DOLLARDE"],
        fr: ["CTRAV"],
      },
      parameters: [
        { kind: "approx-number" },
        { kind: "approx-number" },
      ],
    },
    ([fractionalDollar, fraction], ctx) => {
      const n = Math.floor(fraction as number);
      if (n < 0) return new SpreadsheetError(ErrorType.NUM);
      if (n === 0) return new SpreadsheetError(ErrorType.DIV0);

      const intPart = Math.trunc(fractionalDollar as number);
      const fracPart = (fractionalDollar as number) - intPart;

      const d = Math.floor(Math.log10(n)) + 1;
      const scale = Math.pow(10, d);
      const numerator = Math.round(fracPart * scale);
      const result = intPart + numerator / n;

      return toFiniteNumericResult(result, ctx);
    },
  ),
  defineVectorizedFinancialFunction(
    {
      id: "dollarfr",
      canonicalName: "DOLLARFR",
      category: "financial",
      localizedNames: {
        en: ["DOLLARFR"],
        fr: ["FRACLIGNE"],
      },
      parameters: [
        { kind: "approx-number" },
        { kind: "approx-number" },
      ],
    },
    ([decimalDollar, fraction], ctx) => {
      const n = Math.floor(fraction as number);
      if (n < 0) return new SpreadsheetError(ErrorType.NUM);
      if (n === 0) return new SpreadsheetError(ErrorType.DIV0);

      const intPart = Math.trunc(decimalDollar as number);
      const fracPart = (decimalDollar as number) - intPart;

      const d = Math.floor(Math.log10(n)) + 1;
      const scale = Math.pow(10, d);
      const numerator = fracPart * n;
      const result = intPart + numerator / scale;

      return toFiniteNumericResult(result, ctx);
    },
  ),
];
