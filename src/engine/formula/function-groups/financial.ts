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
  defineVectorizedFormulaFunction,
  type VectorizedFormulaFunctionArgument,
} from "../function-runner";
import {
  differenceInUtcDays,
  getUtcDateFromSerial,
  getWholeDateSerialArg,
  getYearFraction,
} from "./date";
import {
  getCouponsRemaining,
  getDayCountFromStart,
  getDayCountInPeriod,
  getNextCouponDate,
  getPreviousCouponDate,
  rollMonthBackward,
} from "./finance-coupon-schedule";
import { newtonSolve } from "./financial-tvm-follow-ons";
import { buildDateSerial } from "../../temporal";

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
  return defineVectorizedFormulaFunction<FinancialEvalContext>(definition, implementation);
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

/**
 * Evaluate a high-arity formula-function argument list without array
 * broadcasting. The shared vectorized helpers only go up to 6 params; PRICE /
 * YIELD / ACCRINT / ODDFPRICE etc. take 7-9 args, so we defer broadcasting
 * and just collapse ranges/arrays to their top-left cell (matching Excel's
 * general scalar-call convention for functions that are not documented to
 * spill).
 */
function evaluateScalarArgs(
  parameters: readonly FormulaFunctionParameter[],
  args: Parameters<FormulaFunctionDefinition["impl"]>[0],
  ctx: FinancialEvalContext,
  evaluate: Parameters<FormulaFunctionDefinition["impl"]>[2],
): VectorizedFormulaFunctionArgument[] | SpreadsheetError {
  const requiredCount = parameters.filter(
    (parameter) => !parameter.optional && parameter.defaultValue === undefined,
  ).length;
  if (args.length < requiredCount || args.length > parameters.length) {
    return new SpreadsheetError(ErrorType.VALUE);
  }
  const resolved: VectorizedFormulaFunctionArgument[] = [];
  for (let i = 0; i < parameters.length; i += 1) {
    const parameter = parameters[i];
    let raw: FormulaResult;
    if (i < args.length) {
      if (args[i]?.type === "omitted" && parameter.defaultValue !== undefined) {
        raw = typeof parameter.defaultValue === "number"
          ? ctx.numeric.fromNumber(parameter.defaultValue)
          : parameter.defaultValue;
      } else if (args[i]?.type === "omitted" && parameter.optional) {
        raw = null;
      } else {
        raw = evaluate(args[i], ctx);
      }
    } else if (parameter.defaultValue !== undefined) {
      raw = typeof parameter.defaultValue === "number"
        ? ctx.numeric.fromNumber(parameter.defaultValue)
        : parameter.defaultValue;
    } else {
      raw = null;
    }
    if (isError(raw)) return raw;
    // Collapse arrays/ranges to top-left for scalar-call semantics.
    let scalar: CellValue;
    if (isArrayLikeValue(raw)) {
      scalar = raw.values[0]?.[0] ?? null;
    } else {
      scalar = raw as CellValue;
    }
    const coerced = coerceVectorizedArgInline(scalar, parameter, ctx);
    if (isError(coerced)) return coerced;
    resolved.push(coerced);
  }
  return resolved;
}

function coerceVectorizedArgInline(
  value: CellValue,
  parameter: FormulaFunctionParameter,
  ctx: FinancialEvalContext,
): VectorizedFormulaFunctionArgument | SpreadsheetError {
  const kind = parameter.kind ?? "scalar";
  if (kind === "scalar") return value;
  if (kind === "strict-approx-number") {
    if (typeof value === "boolean" || typeof value === "string") {
      return new SpreadsheetError(ErrorType.VALUE);
    }
    const numeric = coerceScalarToNumeric(value, ctx.numeric);
    if (isError(numeric)) return numeric;
    return ctx.numeric.toApproxNumber(numeric);
  }
  const numeric = coerceScalarToNumeric(value, ctx.numeric);
  if (isError(numeric)) return numeric;
  switch (kind) {
    case "approx-number":
      return ctx.numeric.toApproxNumber(numeric);
    case "count":
      return Math.trunc(ctx.numeric.toApproxNumber(numeric));
    default:
      return value;
  }
}

function defineScalarFinancialFunction(
  definition: FinancialFunctionBase & {
    parameters: readonly FormulaFunctionParameter[];
  },
  implementation: (
    args: readonly VectorizedFormulaFunctionArgument[],
    ctx: FinancialEvalContext,
  ) => CellValue,
): FormulaFunctionDefinition {
  const { parameters, ...rest } = definition;
  return {
    ...rest,
    parameters,
    impl: (args, ctx, evaluate) => {
      const resolved = evaluateScalarArgs(parameters, args, ctx, evaluate);
      if (isError(resolved)) return resolved;
      return implementation(resolved, ctx);
    },
  };
}

/**
 * Compute year-fraction (DSM/B) between settlement and maturity per Excel's
 * day-count basis. Shared by DISC, INTRATE, RECEIVED, PRICEDISC, YIELDDISC.
 * Returns #NUM! on invalid basis or if settlement >= maturity.
 */
function securityYearFraction(
  settlementValue: CellValue,
  maturityValue: CellValue,
  basis: number,
  ctx: FinancialEvalContext,
): { yearFraction: number; days: number } | SpreadsheetError {
  const settlementSerial = getWholeDateSerialArg(settlementValue, ctx);
  if (isError(settlementSerial)) return settlementSerial;
  const maturitySerial = getWholeDateSerialArg(maturityValue, ctx);
  if (isError(maturitySerial)) return maturitySerial;
  if (settlementSerial >= maturitySerial) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  if (basis < 0 || basis > 4 || !Number.isFinite(basis)) {
    return new SpreadsheetError(ErrorType.NUM);
  }

  const start = getUtcDateFromSerial(settlementSerial);
  const end = getUtcDateFromSerial(maturitySerial);
  return {
    yearFraction: getYearFraction(start, end, basis),
    days: differenceInUtcDays(start, end),
  };
}

/**
 * Validate and resolve inputs common to all COUP*, DURATION, MDURATION
 * functions. Checks frequency ∈ {1,2,4}, basis ∈ [0,4], settlement < maturity.
 */
function resolveCouponContext(
  settlementValue: CellValue,
  maturityValue: CellValue,
  frequency: number,
  basis: number,
  ctx: FinancialEvalContext,
): {
  settlementSerial: number;
  maturitySerial: number;
  settlementDate: Date;
  maturityDate: Date;
} | SpreadsheetError {
  if (frequency !== 1 && frequency !== 2 && frequency !== 4) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  if (!Number.isFinite(basis) || basis < 0 || basis > 4) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  const settlementSerial = getWholeDateSerialArg(settlementValue, ctx);
  if (isError(settlementSerial)) return settlementSerial;
  const maturitySerial = getWholeDateSerialArg(maturityValue, ctx);
  if (isError(maturitySerial)) return maturitySerial;
  if (settlementSerial >= maturitySerial) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  return {
    settlementSerial,
    maturitySerial,
    settlementDate: getUtcDateFromSerial(settlementSerial),
    maturityDate: getUtcDateFromSerial(maturitySerial),
  };
}

function couponDateToSerial(date: Date): number {
  return buildDateSerial(
    date.getUTCFullYear(),
    date.getUTCMonth() + 1,
    date.getUTCDate(),
  );
}

/**
 * Resolve settlement/maturity serials for T-bill functions which use calendar
 * days only (no basis). Caps the span to one year per MS docs.
 */
function tBillDaySpan(
  settlementValue: CellValue,
  maturityValue: CellValue,
  ctx: FinancialEvalContext,
): { dsm: number } | SpreadsheetError {
  const settlementSerial = getWholeDateSerialArg(settlementValue, ctx);
  if (isError(settlementSerial)) return settlementSerial;
  const maturitySerial = getWholeDateSerialArg(maturityValue, ctx);
  if (isError(maturitySerial)) return maturitySerial;
  if (settlementSerial >= maturitySerial) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  const dsm = maturitySerial - settlementSerial;
  if (dsm > 365) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  return { dsm };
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
  defineVectorizedFinancialFunction(
    {
      id: "disc",
      canonicalName: "DISC",
      category: "financial",
      localizedNames: {
        en: ["DISC"],
        fr: ["TAUX.ESCOMPTE"],
      },
      parameters: [
        {},
        {},
        { kind: "strict-approx-number" },
        { kind: "strict-approx-number" },
        { kind: "count", optional: true, defaultValue: 0 },
      ],
    },
    ([settlement, maturity, pr, redemption, basis], ctx) => {
      if ((pr as number) <= 0 || (redemption as number) <= 0) {
        return new SpreadsheetError(ErrorType.NUM);
      }
      const span = securityYearFraction(
        settlement as CellValue,
        maturity as CellValue,
        basis as number,
        ctx,
      );
      if (isError(span)) return span;
      if (span.yearFraction === 0) return new SpreadsheetError(ErrorType.DIV0);
      const result = ((redemption as number) - (pr as number))
        / (redemption as number)
        / span.yearFraction;
      return toFiniteNumericResult(result, ctx);
    },
  ),
  defineVectorizedFinancialFunction(
    {
      id: "intrate",
      canonicalName: "INTRATE",
      category: "financial",
      localizedNames: {
        en: ["INTRATE"],
        fr: ["TAUX.INTERET"],
      },
      parameters: [
        {},
        {},
        { kind: "strict-approx-number" },
        { kind: "strict-approx-number" },
        { kind: "count", optional: true, defaultValue: 0 },
      ],
    },
    ([settlement, maturity, investment, redemption, basis], ctx) => {
      if ((investment as number) <= 0 || (redemption as number) <= 0) {
        return new SpreadsheetError(ErrorType.NUM);
      }
      const span = securityYearFraction(
        settlement as CellValue,
        maturity as CellValue,
        basis as number,
        ctx,
      );
      if (isError(span)) return span;
      if (span.yearFraction === 0) return new SpreadsheetError(ErrorType.DIV0);
      const result = ((redemption as number) - (investment as number))
        / (investment as number)
        / span.yearFraction;
      return toFiniteNumericResult(result, ctx);
    },
  ),
  defineVectorizedFinancialFunction(
    {
      id: "received",
      canonicalName: "RECEIVED",
      category: "financial",
      localizedNames: {
        en: ["RECEIVED"],
        fr: ["VALEUR.ENCAISSEMENT"],
      },
      parameters: [
        {},
        {},
        { kind: "strict-approx-number" },
        { kind: "strict-approx-number" },
        { kind: "count", optional: true, defaultValue: 0 },
      ],
    },
    ([settlement, maturity, investment, discount, basis], ctx) => {
      if ((investment as number) <= 0 || (discount as number) <= 0) {
        return new SpreadsheetError(ErrorType.NUM);
      }
      const span = securityYearFraction(
        settlement as CellValue,
        maturity as CellValue,
        basis as number,
        ctx,
      );
      if (isError(span)) return span;
      const denom = 1 - (discount as number) * span.yearFraction;
      if (denom === 0) return new SpreadsheetError(ErrorType.DIV0);
      return toFiniteNumericResult((investment as number) / denom, ctx);
    },
  ),
  defineVectorizedFinancialFunction(
    {
      id: "pricedisc",
      canonicalName: "PRICEDISC",
      category: "financial",
      localizedNames: {
        en: ["PRICEDISC"],
        fr: ["VALEUR.ENCAISSEMENT"],
      },
      parameters: [
        {},
        {},
        { kind: "strict-approx-number" },
        { kind: "strict-approx-number" },
        { kind: "count", optional: true, defaultValue: 0 },
      ],
    },
    ([settlement, maturity, discount, redemption, basis], ctx) => {
      if ((discount as number) <= 0 || (redemption as number) <= 0) {
        return new SpreadsheetError(ErrorType.NUM);
      }
      const span = securityYearFraction(
        settlement as CellValue,
        maturity as CellValue,
        basis as number,
        ctx,
      );
      if (isError(span)) return span;
      const result = (redemption as number)
        - (discount as number) * (redemption as number) * span.yearFraction;
      return toFiniteNumericResult(result, ctx);
    },
  ),
  defineVectorizedFinancialFunction(
    {
      id: "yielddisc",
      canonicalName: "YIELDDISC",
      category: "financial",
      localizedNames: {
        en: ["YIELDDISC"],
        fr: ["RENDEMENT.SIMPLE"],
      },
      parameters: [
        {},
        {},
        { kind: "strict-approx-number" },
        { kind: "strict-approx-number" },
        { kind: "count", optional: true, defaultValue: 0 },
      ],
    },
    ([settlement, maturity, pr, redemption, basis], ctx) => {
      if ((pr as number) <= 0 || (redemption as number) <= 0) {
        return new SpreadsheetError(ErrorType.NUM);
      }
      const span = securityYearFraction(
        settlement as CellValue,
        maturity as CellValue,
        basis as number,
        ctx,
      );
      if (isError(span)) return span;
      if (span.yearFraction === 0) return new SpreadsheetError(ErrorType.DIV0);
      const result = ((redemption as number) - (pr as number))
        / (pr as number)
        / span.yearFraction;
      return toFiniteNumericResult(result, ctx);
    },
  ),
  defineVectorizedFinancialFunction(
    {
      id: "tbilleq",
      canonicalName: "TBILLEQ",
      category: "financial",
      localizedNames: {
        en: ["TBILLEQ"],
        fr: ["TAUX.ESCOMPTE.R"],
      },
      parameters: [
        {},
        {},
        { kind: "strict-approx-number" },
      ],
    },
    ([settlement, maturity, discount], ctx) => {
      if ((discount as number) <= 0) {
        return new SpreadsheetError(ErrorType.NUM);
      }
      const span = tBillDaySpan(settlement as CellValue, maturity as CellValue, ctx);
      if (isError(span)) return span;
      const denom = 360 - (discount as number) * span.dsm;
      if (denom <= 0) return new SpreadsheetError(ErrorType.NUM);
      const result = (365 * (discount as number)) / denom;
      return toFiniteNumericResult(result, ctx);
    },
  ),
  defineVectorizedFinancialFunction(
    {
      id: "tbillprice",
      canonicalName: "TBILLPRICE",
      category: "financial",
      localizedNames: {
        en: ["TBILLPRICE"],
        fr: ["PRIX.BON.TRESOR"],
      },
      parameters: [
        {},
        {},
        { kind: "strict-approx-number" },
      ],
    },
    ([settlement, maturity, discount], ctx) => {
      if ((discount as number) <= 0) {
        return new SpreadsheetError(ErrorType.NUM);
      }
      const span = tBillDaySpan(settlement as CellValue, maturity as CellValue, ctx);
      if (isError(span)) return span;
      const result = 100 * (1 - (discount as number) * span.dsm / 360);
      if (result <= 0) return new SpreadsheetError(ErrorType.NUM);
      return toFiniteNumericResult(result, ctx);
    },
  ),
  defineVectorizedFinancialFunction(
    {
      id: "tbillyield",
      canonicalName: "TBILLYIELD",
      category: "financial",
      localizedNames: {
        en: ["TBILLYIELD"],
        fr: ["RENDEMENT.BON.TRESOR"],
      },
      parameters: [
        {},
        {},
        { kind: "strict-approx-number" },
      ],
    },
    ([settlement, maturity, pr], ctx) => {
      if ((pr as number) <= 0) {
        return new SpreadsheetError(ErrorType.NUM);
      }
      const span = tBillDaySpan(settlement as CellValue, maturity as CellValue, ctx);
      if (isError(span)) return span;
      if (span.dsm === 0) return new SpreadsheetError(ErrorType.DIV0);
      const result = ((100 - (pr as number)) / (pr as number)) * (360 / span.dsm);
      return toFiniteNumericResult(result, ctx);
    },
  ),
  defineVectorizedFinancialFunction(
    {
      id: "coupdaybs",
      canonicalName: "COUPDAYBS",
      category: "financial",
      localizedNames: {
        en: ["COUPDAYBS"],
        fr: ["NB.JOURS.COUPON.PREC"],
      },
      parameters: [
        {},
        {},
        { kind: "count" },
        { kind: "count", optional: true, defaultValue: 0 },
      ],
    },
    ([settlement, maturity, frequency, basis], ctx) => {
      const ctxResolved = resolveCouponContext(
        settlement as CellValue,
        maturity as CellValue,
        frequency as number,
        basis as number,
        ctx,
      );
      if (isError(ctxResolved)) return ctxResolved;
      const prev = getPreviousCouponDate(
        ctxResolved.settlementDate,
        ctxResolved.maturityDate,
        frequency as number,
      );
      const days = getDayCountFromStart(
        basis as number,
        frequency as number,
        prev,
        ctxResolved.settlementDate,
      );
      return toFiniteNumericResult(days, ctx);
    },
  ),
  defineVectorizedFinancialFunction(
    {
      id: "coupdays",
      canonicalName: "COUPDAYS",
      category: "financial",
      localizedNames: {
        en: ["COUPDAYS"],
        fr: ["NB.JOURS.COUPONS"],
      },
      parameters: [
        {},
        {},
        { kind: "count" },
        { kind: "count", optional: true, defaultValue: 0 },
      ],
    },
    ([settlement, maturity, frequency, basis], ctx) => {
      const ctxResolved = resolveCouponContext(
        settlement as CellValue,
        maturity as CellValue,
        frequency as number,
        basis as number,
        ctx,
      );
      if (isError(ctxResolved)) return ctxResolved;
      const prev = getPreviousCouponDate(
        ctxResolved.settlementDate,
        ctxResolved.maturityDate,
        frequency as number,
      );
      const next = getNextCouponDate(
        ctxResolved.settlementDate,
        ctxResolved.maturityDate,
        frequency as number,
      );
      const days = getDayCountInPeriod(
        basis as number,
        frequency as number,
        prev,
        next,
      );
      return toFiniteNumericResult(days, ctx);
    },
  ),
  defineVectorizedFinancialFunction(
    {
      id: "coupdaysnc",
      canonicalName: "COUPDAYSNC",
      category: "financial",
      localizedNames: {
        en: ["COUPDAYSNC"],
        fr: ["NB.JOURS.COUPON.SUIV"],
      },
      parameters: [
        {},
        {},
        { kind: "count" },
        { kind: "count", optional: true, defaultValue: 0 },
      ],
    },
    ([settlement, maturity, frequency, basis], ctx) => {
      const ctxResolved = resolveCouponContext(
        settlement as CellValue,
        maturity as CellValue,
        frequency as number,
        basis as number,
        ctx,
      );
      if (isError(ctxResolved)) return ctxResolved;
      const prev = getPreviousCouponDate(
        ctxResolved.settlementDate,
        ctxResolved.maturityDate,
        frequency as number,
      );
      const next = getNextCouponDate(
        ctxResolved.settlementDate,
        ctxResolved.maturityDate,
        frequency as number,
      );
      const totalInPeriod = getDayCountInPeriod(
        basis as number,
        frequency as number,
        prev,
        next,
      );
      const fromStart = getDayCountFromStart(
        basis as number,
        frequency as number,
        prev,
        ctxResolved.settlementDate,
      );
      return toFiniteNumericResult(totalInPeriod - fromStart, ctx);
    },
  ),
  defineVectorizedFinancialFunction(
    {
      id: "coupncd",
      canonicalName: "COUPNCD",
      category: "financial",
      localizedNames: {
        en: ["COUPNCD"],
        fr: ["DATE.COUPON.SUIV"],
      },
      parameters: [
        {},
        {},
        { kind: "count" },
        { kind: "count", optional: true, defaultValue: 0 },
      ],
    },
    ([settlement, maturity, frequency, basis], ctx) => {
      const ctxResolved = resolveCouponContext(
        settlement as CellValue,
        maturity as CellValue,
        frequency as number,
        basis as number,
        ctx,
      );
      if (isError(ctxResolved)) return ctxResolved;
      const next = getNextCouponDate(
        ctxResolved.settlementDate,
        ctxResolved.maturityDate,
        frequency as number,
      );
      return toFiniteNumericResult(couponDateToSerial(next), ctx);
    },
  ),
  defineVectorizedFinancialFunction(
    {
      id: "couppcd",
      canonicalName: "COUPPCD",
      category: "financial",
      localizedNames: {
        en: ["COUPPCD"],
        fr: ["DATE.COUPON.PREC"],
      },
      parameters: [
        {},
        {},
        { kind: "count" },
        { kind: "count", optional: true, defaultValue: 0 },
      ],
    },
    ([settlement, maturity, frequency, basis], ctx) => {
      const ctxResolved = resolveCouponContext(
        settlement as CellValue,
        maturity as CellValue,
        frequency as number,
        basis as number,
        ctx,
      );
      if (isError(ctxResolved)) return ctxResolved;
      const prev = getPreviousCouponDate(
        ctxResolved.settlementDate,
        ctxResolved.maturityDate,
        frequency as number,
      );
      return toFiniteNumericResult(couponDateToSerial(prev), ctx);
    },
  ),
  defineVectorizedFinancialFunction(
    {
      id: "coupnum",
      canonicalName: "COUPNUM",
      category: "financial",
      localizedNames: {
        en: ["COUPNUM"],
        fr: ["NB.COUPONS"],
      },
      parameters: [
        {},
        {},
        { kind: "count" },
        { kind: "count", optional: true, defaultValue: 0 },
      ],
    },
    ([settlement, maturity, frequency, basis], ctx) => {
      const ctxResolved = resolveCouponContext(
        settlement as CellValue,
        maturity as CellValue,
        frequency as number,
        basis as number,
        ctx,
      );
      if (isError(ctxResolved)) return ctxResolved;
      const n = getCouponsRemaining(
        ctxResolved.settlementDate,
        ctxResolved.maturityDate,
        frequency as number,
      );
      return toFiniteNumericResult(n, ctx);
    },
  ),
  defineVectorizedFinancialFunction(
    {
      id: "duration",
      canonicalName: "DURATION",
      category: "financial",
      localizedNames: {
        en: ["DURATION"],
        fr: ["DUREE"],
      },
      parameters: [
        {},
        {},
        { kind: "strict-approx-number" },
        { kind: "strict-approx-number" },
        { kind: "count" },
        { kind: "count", optional: true, defaultValue: 0 },
      ],
    },
    ([settlement, maturity, coupon, yld, frequency, basis], ctx) => {
      if ((coupon as number) < 0 || (yld as number) < 0) {
        return new SpreadsheetError(ErrorType.NUM);
      }
      const ctxResolved = resolveCouponContext(
        settlement as CellValue,
        maturity as CellValue,
        frequency as number,
        basis as number,
        ctx,
      );
      if (isError(ctxResolved)) return ctxResolved;
      const result = computeMacaulayDuration(
        ctxResolved.settlementDate,
        ctxResolved.maturityDate,
        coupon as number,
        yld as number,
        frequency as number,
        basis as number,
      );
      return toFiniteNumericResult(result, ctx);
    },
  ),
  defineVectorizedFinancialFunction(
    {
      id: "mduration",
      canonicalName: "MDURATION",
      category: "financial",
      localizedNames: {
        en: ["MDURATION"],
        fr: ["DUREE.MODIFIEE"],
      },
      parameters: [
        {},
        {},
        { kind: "strict-approx-number" },
        { kind: "strict-approx-number" },
        { kind: "count" },
        { kind: "count", optional: true, defaultValue: 0 },
      ],
    },
    ([settlement, maturity, coupon, yld, frequency, basis], ctx) => {
      if ((coupon as number) < 0 || (yld as number) < 0) {
        return new SpreadsheetError(ErrorType.NUM);
      }
      const ctxResolved = resolveCouponContext(
        settlement as CellValue,
        maturity as CellValue,
        frequency as number,
        basis as number,
        ctx,
      );
      if (isError(ctxResolved)) return ctxResolved;
      const macaulay = computeMacaulayDuration(
        ctxResolved.settlementDate,
        ctxResolved.maturityDate,
        coupon as number,
        yld as number,
        frequency as number,
        basis as number,
      );
      const result = macaulay / (1 + (yld as number) / (frequency as number));
      return toFiniteNumericResult(result, ctx);
    },
  ),
  defineScalarFinancialFunction(
    {
      id: "accrint",
      canonicalName: "ACCRINT",
      category: "financial",
      localizedNames: {
        en: ["ACCRINT"],
        fr: ["INTERET.ACC"],
      },
      parameters: [
        {},
        {},
        {},
        { kind: "strict-approx-number" },
        { kind: "strict-approx-number" },
        { kind: "count" },
        { kind: "count", optional: true, defaultValue: 0 },
        { kind: "approx-number", optional: true, defaultValue: 1 },
      ],
    },
    ([issue, firstInterest, settlement, rate, par, frequency, basis, calcMethod], ctx) => {
      if ((rate as number) <= 0 || (par as number) <= 0) {
        return new SpreadsheetError(ErrorType.NUM);
      }
      if (frequency !== 1 && frequency !== 2 && frequency !== 4) {
        return new SpreadsheetError(ErrorType.NUM);
      }
      if (!Number.isFinite(basis as number) || (basis as number) < 0 || (basis as number) > 4) {
        return new SpreadsheetError(ErrorType.NUM);
      }
      const issueSerial = getWholeDateSerialArg(issue as CellValue, ctx);
      if (isError(issueSerial)) return issueSerial;
      const firstSerial = getWholeDateSerialArg(firstInterest as CellValue, ctx);
      if (isError(firstSerial)) return firstSerial;
      const settleSerial = getWholeDateSerialArg(settlement as CellValue, ctx);
      if (isError(settleSerial)) return settleSerial;
      if (issueSerial >= settleSerial) {
        return new SpreadsheetError(ErrorType.NUM);
      }
      const useFromIssue = (calcMethod as number) !== 0 || settleSerial <= firstSerial;
      const accrualStartSerial = useFromIssue ? issueSerial : firstSerial;
      if (accrualStartSerial >= settleSerial) {
        return toFiniteNumericResult(0, ctx);
      }
      const start = getUtcDateFromSerial(accrualStartSerial);
      const end = getUtcDateFromSerial(settleSerial);

      // Basis 1 (actual/actual) requires quasi-coupon summation: each quasi-coupon
      // period contributes intersection_days / period_days, summed and divided by
      // frequency. Other bases reduce to plain YEARFRAC over the accrual span.
      if ((basis as number) === 1) {
        const firstInterestDate = getUtcDateFromSerial(firstSerial);
        const freq = frequency as number;
        const stepMonths = 12 / freq;
        // Quasi-coupon schedule indexed by n, pivoted on first_interest so EOM
        // clamping is preserved across rolls. n=0 is first_interest itself.
        const couponDate = (n: number): Date => rollMonthBackward(firstInterestDate, -stepMonths * n);
        // Find k such that couponDate(k) <= accrualStart < couponDate(k+1).
        let k: number;
        if (start.getTime() >= firstInterestDate.getTime()) {
          k = 0;
          while (couponDate(k + 1).getTime() <= start.getTime()) k += 1;
        } else {
          k = -1;
          while (couponDate(k).getTime() > start.getTime()) k -= 1;
        }
        let sum = 0;
        for (let guard = 0; guard < 10_000; guard += 1) {
          const periodStart = couponDate(k);
          const periodEnd = couponDate(k + 1);
          const periodDays = differenceInUtcDays(periodStart, periodEnd);
          if (periodDays <= 0) break;
          const overlapStart = Math.max(periodStart.getTime(), start.getTime());
          const overlapEnd = Math.min(periodEnd.getTime(), end.getTime());
          if (overlapEnd > overlapStart) {
            const overlapDays = Math.round((overlapEnd - overlapStart) / (86400 * 1000));
            sum += overlapDays / periodDays;
          }
          if (periodEnd.getTime() >= end.getTime()) break;
          k += 1;
        }
        const result = (par as number) * (rate as number) * sum / freq;
        return toFiniteNumericResult(result, ctx);
      }

      const yearFraction = getYearFraction(start, end, basis as number);
      const result = (par as number) * (rate as number) * yearFraction;
      return toFiniteNumericResult(result, ctx);
    },
  ),
  defineVectorizedFinancialFunction(
    {
      id: "accrintm",
      canonicalName: "ACCRINTM",
      category: "financial",
      localizedNames: {
        en: ["ACCRINTM"],
        fr: ["INTERET.ACC.MAT"],
      },
      parameters: [
        {},
        {},
        { kind: "strict-approx-number" },
        { kind: "strict-approx-number" },
        { kind: "count", optional: true, defaultValue: 0 },
      ],
    },
    ([issue, settlement, rate, par, basis], ctx) => {
      if ((rate as number) <= 0 || (par as number) <= 0) {
        return new SpreadsheetError(ErrorType.NUM);
      }
      if (!Number.isFinite(basis as number) || (basis as number) < 0 || (basis as number) > 4) {
        return new SpreadsheetError(ErrorType.NUM);
      }
      const issueSerial = getWholeDateSerialArg(issue as CellValue, ctx);
      if (isError(issueSerial)) return issueSerial;
      const settleSerial = getWholeDateSerialArg(settlement as CellValue, ctx);
      if (isError(settleSerial)) return settleSerial;
      if (issueSerial >= settleSerial) {
        return new SpreadsheetError(ErrorType.NUM);
      }
      const start = getUtcDateFromSerial(issueSerial);
      const end = getUtcDateFromSerial(settleSerial);
      const yearFraction = getYearFraction(start, end, basis as number);
      const result = (par as number) * (rate as number) * yearFraction;
      return toFiniteNumericResult(result, ctx);
    },
  ),
  defineScalarFinancialFunction(
    {
      id: "price",
      canonicalName: "PRICE",
      category: "financial",
      localizedNames: {
        en: ["PRICE"],
        fr: ["PRIX.TITRE"],
      },
      parameters: [
        {},
        {},
        { kind: "strict-approx-number" },
        { kind: "strict-approx-number" },
        { kind: "strict-approx-number" },
        { kind: "count" },
        { kind: "count", optional: true, defaultValue: 0 },
      ],
    },
    ([settlement, maturity, rate, yld, redemption, frequency, basis], ctx) => {
      if ((rate as number) < 0 || (yld as number) < 0 || (redemption as number) <= 0) {
        return new SpreadsheetError(ErrorType.NUM);
      }
      const ctxResolved = resolveCouponContext(
        settlement as CellValue,
        maturity as CellValue,
        frequency as number,
        basis as number,
        ctx,
      );
      if (isError(ctxResolved)) return ctxResolved;
      const result = computePrice(
        ctxResolved.settlementDate,
        ctxResolved.maturityDate,
        rate as number,
        yld as number,
        redemption as number,
        frequency as number,
        basis as number,
      );
      return toFiniteNumericResult(result, ctx);
    },
  ),
  defineScalarFinancialFunction(
    {
      id: "yield",
      canonicalName: "YIELD",
      category: "financial",
      localizedNames: {
        en: ["YIELD"],
        fr: ["RENDEMENT.TITRE"],
      },
      parameters: [
        {},
        {},
        { kind: "strict-approx-number" },
        { kind: "strict-approx-number" },
        { kind: "strict-approx-number" },
        { kind: "count" },
        { kind: "count", optional: true, defaultValue: 0 },
      ],
    },
    ([settlement, maturity, rate, pr, redemption, frequency, basis], ctx) => {
      if (
        (rate as number) < 0
        || (pr as number) <= 0
        || (redemption as number) <= 0
      ) {
        return new SpreadsheetError(ErrorType.NUM);
      }
      const ctxResolved = resolveCouponContext(
        settlement as CellValue,
        maturity as CellValue,
        frequency as number,
        basis as number,
        ctx,
      );
      if (isError(ctxResolved)) return ctxResolved;
      const result = computeYield(
        ctxResolved.settlementDate,
        ctxResolved.maturityDate,
        rate as number,
        pr as number,
        redemption as number,
        frequency as number,
        basis as number,
      );
      if (isError(result)) return result;
      return toFiniteNumericResult(result, ctx);
    },
  ),
  defineVectorizedFinancialFunction(
    {
      id: "pricemat",
      canonicalName: "PRICEMAT",
      category: "financial",
      localizedNames: {
        en: ["PRICEMAT"],
        fr: ["PRIX.TITRE.ECHEANCE"],
      },
      parameters: [
        {},
        {},
        {},
        { kind: "strict-approx-number" },
        { kind: "strict-approx-number" },
        { kind: "count", optional: true, defaultValue: 0 },
      ],
    },
    ([settlement, maturity, issue, rate, yld, basis], ctx) => {
      const result = computePriceMat(
        settlement as CellValue,
        maturity as CellValue,
        issue as CellValue,
        rate as number,
        yld as number,
        basis as number,
        ctx,
      );
      if (isError(result)) return result;
      return toFiniteNumericResult(result, ctx);
    },
  ),
  defineVectorizedFinancialFunction(
    {
      id: "yieldmat",
      canonicalName: "YIELDMAT",
      category: "financial",
      localizedNames: {
        en: ["YIELDMAT"],
        fr: ["RENDEMENT.TITRE.ECHEANCE"],
      },
      parameters: [
        {},
        {},
        {},
        { kind: "strict-approx-number" },
        { kind: "strict-approx-number" },
        { kind: "count", optional: true, defaultValue: 0 },
      ],
    },
    ([settlement, maturity, issue, rate, pr, basis], ctx) => {
      if ((rate as number) < 0 || (pr as number) <= 0) {
        return new SpreadsheetError(ErrorType.NUM);
      }
      const resolved = resolvePriceMatDates(
        settlement as CellValue,
        maturity as CellValue,
        issue as CellValue,
        basis as number,
        ctx,
      );
      if (isError(resolved)) return resolved;
      const { A, DIM, DSM, B } = resolved;
      // YIELDMAT inverts PRICEMAT's closed form:
      //   yld = ((100 + 100*rate*DIM/B) / (pr + 100*rate*A/B) − 1) * B/DSM
      const denominator = (pr as number) + 100 * (rate as number) * A / B;
      if (denominator <= 0) return new SpreadsheetError(ErrorType.NUM);
      const numerator = 100 + 100 * (rate as number) * DIM / B;
      if (DSM === 0) return new SpreadsheetError(ErrorType.DIV0);
      const result = (numerator / denominator - 1) * (B / DSM);
      return toFiniteNumericResult(result, ctx);
    },
  ),
  defineScalarFinancialFunction(
    {
      id: "oddfprice",
      canonicalName: "ODDFPRICE",
      category: "financial",
      localizedNames: {
        en: ["ODDFPRICE"],
        fr: ["PRIX.PCOUPON.IRREG"],
      },
      parameters: [
        {},
        {},
        {},
        {},
        { kind: "strict-approx-number" },
        { kind: "strict-approx-number" },
        { kind: "strict-approx-number" },
        { kind: "count" },
        { kind: "count", optional: true, defaultValue: 0 },
      ],
    },
    ([settlement, maturity, issue, firstCoupon, rate, yld, redemption, frequency, basis], ctx) => {
      if (
        (rate as number) < 0
        || (yld as number) < 0
        || (redemption as number) <= 0
      ) {
        return new SpreadsheetError(ErrorType.NUM);
      }
      const resolved = resolveOddFirstDates(
        settlement as CellValue,
        maturity as CellValue,
        issue as CellValue,
        firstCoupon as CellValue,
        frequency as number,
        basis as number,
        ctx,
      );
      if (isError(resolved)) return resolved;
      const result = computeOddFPrice(
        resolved,
        rate as number,
        yld as number,
        redemption as number,
        frequency as number,
        basis as number,
      );
      return toFiniteNumericResult(result, ctx);
    },
  ),
  defineScalarFinancialFunction(
    {
      id: "oddfyield",
      canonicalName: "ODDFYIELD",
      category: "financial",
      localizedNames: {
        en: ["ODDFYIELD"],
        fr: ["REND.PCOUPON.IRREG"],
      },
      parameters: [
        {},
        {},
        {},
        {},
        { kind: "strict-approx-number" },
        { kind: "strict-approx-number" },
        { kind: "strict-approx-number" },
        { kind: "count" },
        { kind: "count", optional: true, defaultValue: 0 },
      ],
    },
    ([settlement, maturity, issue, firstCoupon, rate, pr, redemption, frequency, basis], ctx) => {
      if (
        (rate as number) < 0
        || (pr as number) <= 0
        || (redemption as number) <= 0
      ) {
        return new SpreadsheetError(ErrorType.NUM);
      }
      const resolved = resolveOddFirstDates(
        settlement as CellValue,
        maturity as CellValue,
        issue as CellValue,
        firstCoupon as CellValue,
        frequency as number,
        basis as number,
        ctx,
      );
      if (isError(resolved)) return resolved;
      const residual = (y: number) =>
        computeOddFPrice(
          resolved,
          rate as number,
          y,
          redemption as number,
          frequency as number,
          basis as number,
        ) - (pr as number);
      const derivative = (y: number) => {
        const h = 1e-6;
        return (
          computeOddFPrice(
            resolved,
            rate as number,
            y + h,
            redemption as number,
            frequency as number,
            basis as number,
          )
          - computeOddFPrice(
            resolved,
            rate as number,
            y - h,
            redemption as number,
            frequency as number,
            basis as number,
          )
        ) / (2 * h);
      };
      const solution = newtonSolve(residual, derivative, 0.05, {
        maxIter: 100,
        tolerance: 1e-8,
      });
      if (isError(solution)) return solution;
      return toFiniteNumericResult(solution, ctx);
    },
  ),
  defineScalarFinancialFunction(
    {
      id: "oddlprice",
      canonicalName: "ODDLPRICE",
      category: "financial",
      localizedNames: {
        en: ["ODDLPRICE"],
        fr: ["PRIX.DCOUPON.IRREG"],
      },
      parameters: [
        {},
        {},
        {},
        { kind: "strict-approx-number" },
        { kind: "strict-approx-number" },
        { kind: "strict-approx-number" },
        { kind: "count" },
        { kind: "count", optional: true, defaultValue: 0 },
      ],
    },
    ([settlement, maturity, lastInterest, rate, yld, redemption, frequency, basis], ctx) => {
      if (
        (rate as number) < 0
        || (yld as number) < 0
        || (redemption as number) <= 0
      ) {
        return new SpreadsheetError(ErrorType.NUM);
      }
      const resolved = resolveOddLastDates(
        settlement as CellValue,
        maturity as CellValue,
        lastInterest as CellValue,
        frequency as number,
        basis as number,
        ctx,
      );
      if (isError(resolved)) return resolved;
      const result = computeOddLPrice(
        resolved,
        rate as number,
        yld as number,
        redemption as number,
        frequency as number,
        basis as number,
      );
      return toFiniteNumericResult(result, ctx);
    },
  ),
  defineScalarFinancialFunction(
    {
      id: "oddlyield",
      canonicalName: "ODDLYIELD",
      category: "financial",
      localizedNames: {
        en: ["ODDLYIELD"],
        fr: ["REND.DCOUPON.IRREG"],
      },
      parameters: [
        {},
        {},
        {},
        { kind: "strict-approx-number" },
        { kind: "strict-approx-number" },
        { kind: "strict-approx-number" },
        { kind: "count" },
        { kind: "count", optional: true, defaultValue: 0 },
      ],
    },
    ([settlement, maturity, lastInterest, rate, pr, redemption, frequency, basis], ctx) => {
      if (
        (rate as number) < 0
        || (pr as number) <= 0
        || (redemption as number) <= 0
      ) {
        return new SpreadsheetError(ErrorType.NUM);
      }
      const resolved = resolveOddLastDates(
        settlement as CellValue,
        maturity as CellValue,
        lastInterest as CellValue,
        frequency as number,
        basis as number,
        ctx,
      );
      if (isError(resolved)) return resolved;
      const result = computeOddLYield(
        resolved,
        rate as number,
        pr as number,
        redemption as number,
        frequency as number,
      );
      if (isError(result)) return result;
      return toFiniteNumericResult(result, ctx);
    },
  ),
];

/**
 * Macaulay duration per MS: D = Σ t_k · PV(CF_k) / Price, where
 *   - t_k is time in years to cash flow k, expressed as (k − a)/frequency,
 *     with a = COUPDAYBS / COUPDAYS (the settled-into-period fraction).
 *   - CF_k is the coupon (100·coupon/freq) for k=1..N-1 and
 *     coupon + redemption (100·(1 + coupon/freq)) at k=N.
 *   - Each CF is discounted by (1 + yld/freq)^(k − a).
 *   - Par assumed 100; the 100 factors cancel in the ratio but we keep them
 *     explicit for clarity.
 */
function computeMacaulayDuration(
  settlementDate: Date,
  maturityDate: Date,
  coupon: number,
  yld: number,
  frequency: number,
  basis: number,
): number {
  const n = getCouponsRemaining(settlementDate, maturityDate, frequency);
  const prev = getPreviousCouponDate(settlementDate, maturityDate, frequency);
  const next = getNextCouponDate(settlementDate, maturityDate, frequency);
  const periodDays = getDayCountInPeriod(basis, frequency, prev, next);
  const daysBs = getDayCountFromStart(basis, frequency, prev, settlementDate);
  const a = daysBs / periodDays;

  const periodYield = yld / frequency;
  const periodCoupon = (coupon * 100) / frequency;
  const redemption = 100;
  const discountBase = 1 + periodYield;

  let pvSum = 0;
  let weightedSum = 0;
  for (let k = 1; k <= n; k += 1) {
    const cashflow = k === n ? periodCoupon + redemption : periodCoupon;
    const tPeriods = k - a;
    const tYears = tPeriods / frequency;
    const pv = cashflow / Math.pow(discountBase, tPeriods);
    pvSum += pv;
    weightedSum += tYears * pv;
  }
  return weightedSum / pvSum;
}

/**
 * PRICE per MS: for N > 1 remaining coupons the bond is valued using
 * compound discounting with a fractional first exponent DSC/E; for N = 1
 * Excel switches to simple-interest discounting (matching the T-bill-style
 * last-period convention also used by ODDLPRICE short-odd).
 *
 *   PRICE = Σ_{k=1..N} (100·rate/f)/(1+y/f)^(k-1+DSC/E)
 *         + redemption/(1+y/f)^(N-1+DSC/E)
 *         − 100·rate/f · A/E     (for N > 1)
 *
 *   PRICE = (redemption + 100·rate/f) / (1 + (DSC/E)·(y/f))
 *         − 100·rate/f · A/E     (for N = 1)
 */
function computePrice(
  settlementDate: Date,
  maturityDate: Date,
  rate: number,
  yld: number,
  redemption: number,
  frequency: number,
  basis: number,
): number {
  const n = getCouponsRemaining(settlementDate, maturityDate, frequency);
  const prev = getPreviousCouponDate(settlementDate, maturityDate, frequency);
  const next = getNextCouponDate(settlementDate, maturityDate, frequency);
  const E = getDayCountInPeriod(basis, frequency, prev, next);
  const A = getDayCountFromStart(basis, frequency, prev, settlementDate);
  const DSC = E - A;
  const coupon = (100 * rate) / frequency;
  const accrued = coupon * (A / E);

  if (n === 1) {
    const denom = 1 + (DSC / E) * (yld / frequency);
    return (redemption + coupon) / denom - accrued;
  }

  const periodYield = yld / frequency;
  const baseFactor = 1 + periodYield;
  const fractional = DSC / E;
  let pv = 0;
  for (let k = 1; k <= n; k += 1) {
    const exponent = (k - 1) + fractional;
    pv += coupon / Math.pow(baseFactor, exponent);
  }
  pv += redemption / Math.pow(baseFactor, (n - 1) + fractional);
  return pv - accrued;
}

function computeYield(
  settlementDate: Date,
  maturityDate: Date,
  rate: number,
  pr: number,
  redemption: number,
  frequency: number,
  basis: number,
): number | SpreadsheetError {
  const n = getCouponsRemaining(settlementDate, maturityDate, frequency);
  // N = 1 closed-form inversion of the simple-interest PRICE formula.
  if (n === 1) {
    const prev = getPreviousCouponDate(settlementDate, maturityDate, frequency);
    const next = getNextCouponDate(settlementDate, maturityDate, frequency);
    const E = getDayCountInPeriod(basis, frequency, prev, next);
    const A = getDayCountFromStart(basis, frequency, prev, settlementDate);
    const DSC = E - A;
    const coupon = (100 * rate) / frequency;
    const priceTerm = pr + coupon * (A / E);
    if (priceTerm <= 0 || DSC === 0) return new SpreadsheetError(ErrorType.NUM);
    return ((redemption + coupon) / priceTerm - 1) * (frequency * E / DSC);
  }
  const residual = (y: number) =>
    computePrice(
      settlementDate,
      maturityDate,
      rate,
      y,
      redemption,
      frequency,
      basis,
    ) - pr;
  const derivative = (y: number) => {
    const h = 1e-6;
    return (
      computePrice(settlementDate, maturityDate, rate, y + h, redemption, frequency, basis)
      - computePrice(settlementDate, maturityDate, rate, y - h, redemption, frequency, basis)
    ) / (2 * h);
  };
  return newtonSolve(residual, derivative, 0.05, { maxIter: 100, tolerance: 1e-8 });
}

/** PRICEMAT / YIELDMAT share day-count resolution. Requires issue < settlement < maturity. */
function resolvePriceMatDates(
  settlementValue: CellValue,
  maturityValue: CellValue,
  issueValue: CellValue,
  basis: number,
  ctx: FinancialEvalContext,
): { A: number; DIM: number; DSM: number; B: number } | SpreadsheetError {
  if (!Number.isFinite(basis) || basis < 0 || basis > 4) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  const settlementSerial = getWholeDateSerialArg(settlementValue, ctx);
  if (isError(settlementSerial)) return settlementSerial;
  const maturitySerial = getWholeDateSerialArg(maturityValue, ctx);
  if (isError(maturitySerial)) return maturitySerial;
  const issueSerial = getWholeDateSerialArg(issueValue, ctx);
  if (isError(issueSerial)) return issueSerial;
  if (settlementSerial >= maturitySerial) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  if (issueSerial >= settlementSerial) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  const issueDate = getUtcDateFromSerial(issueSerial);
  const settlementDate = getUtcDateFromSerial(settlementSerial);
  const maturityDate = getUtcDateFromSerial(maturitySerial);
  // MS PRICEMAT denominators use year-fraction under basis; DIM/A/DSM multiplied
  // by B cancels the year-length division, so we convert through getYearFraction
  // and work with raw day-like fractions scaled by a nominal annual basis B=1.
  // Using B=1 simplifies the formula to rate·yearFraction instead of rate·days/B.
  const yfIssueToMaturity = getYearFraction(issueDate, maturityDate, basis);
  const yfSettleToMaturity = getYearFraction(settlementDate, maturityDate, basis);
  const yfIssueToSettle = getYearFraction(issueDate, settlementDate, basis);
  return { A: yfIssueToSettle, DIM: yfIssueToMaturity, DSM: yfSettleToMaturity, B: 1 };
}

/**
 * PRICEMAT per MS:
 *   PRICEMAT = (100 + 100·rate·DIM/B)/(1 + yld·DSM/B) − 100·rate·A/B
 * Here DIM/B, DSM/B, A/B are pre-computed year-fractions (B=1) so the code
 * reads directly as rate·yf and yld·yf.
 */
function computePriceMat(
  settlementValue: CellValue,
  maturityValue: CellValue,
  issueValue: CellValue,
  rate: number,
  yld: number,
  basis: number,
  ctx: FinancialEvalContext,
): number | SpreadsheetError {
  if (rate < 0 || yld < 0) return new SpreadsheetError(ErrorType.NUM);
  const resolved = resolvePriceMatDates(settlementValue, maturityValue, issueValue, basis, ctx);
  if (isError(resolved)) return resolved;
  const { A, DIM, DSM } = resolved;
  const denom = 1 + yld * DSM;
  if (denom === 0) return new SpreadsheetError(ErrorType.DIV0);
  return (100 + 100 * rate * DIM) / denom - 100 * rate * A;
}

interface OddFirstContext {
  settlementDate: Date;
  maturityDate: Date;
  issueDate: Date;
  firstCouponDate: Date;
  frequency: number;
  basis: number;
  // Normal coupon period (E) anchored to the first_coupon schedule.
  E: number;
  // DFC = days from issue to first_coupon under basis (for the odd first period).
  DFC: number;
  // A = days from issue to settlement under basis (accrued within odd period).
  A: number;
  // DSC = days from settlement to first_coupon under basis.
  DSC: number;
  // N = number of coupons from first_coupon..maturity, inclusive (1 + full periods).
  N: number;
}

/** Build the quasi-coupon frame used by ODDFPRICE/ODDFYIELD. Requires
 *  maturity > first_coupon > settlement > issue and valid freq/basis. */
function resolveOddFirstDates(
  settlementValue: CellValue,
  maturityValue: CellValue,
  issueValue: CellValue,
  firstCouponValue: CellValue,
  frequency: number,
  basis: number,
  ctx: FinancialEvalContext,
): OddFirstContext | SpreadsheetError {
  if (frequency !== 1 && frequency !== 2 && frequency !== 4) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  if (!Number.isFinite(basis) || basis < 0 || basis > 4) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  const settlementSerial = getWholeDateSerialArg(settlementValue, ctx);
  if (isError(settlementSerial)) return settlementSerial;
  const maturitySerial = getWholeDateSerialArg(maturityValue, ctx);
  if (isError(maturitySerial)) return maturitySerial;
  const issueSerial = getWholeDateSerialArg(issueValue, ctx);
  if (isError(issueSerial)) return issueSerial;
  const firstSerial = getWholeDateSerialArg(firstCouponValue, ctx);
  if (isError(firstSerial)) return firstSerial;

  if (!(maturitySerial > firstSerial && firstSerial > settlementSerial && settlementSerial > issueSerial)) {
    return new SpreadsheetError(ErrorType.NUM);
  }

  const settlementDate = getUtcDateFromSerial(settlementSerial);
  const maturityDate = getUtcDateFromSerial(maturitySerial);
  const issueDate = getUtcDateFromSerial(issueSerial);
  const firstCouponDate = getUtcDateFromSerial(firstSerial);

  // Normal period dates roll backward from first_coupon at freq, using the
  // same EOM-preserving convention as the rest of the coupon helpers.
  const step = 12 / frequency;
  const priorQuasi = rollMonthBackward(firstCouponDate, step);
  const E = getDayCountInPeriod(basis, frequency, priorQuasi, firstCouponDate);

  // For the short-odd case (DFC < E) the first period is a single fractional
  // subperiod. We always compute DFC, A, DSC under basis over the actual
  // issue→first_coupon span so both regimes share accrual accounting.
  const DFC = getDayCountFromStart(basis, frequency, issueDate, firstCouponDate);
  const A = getDayCountFromStart(basis, frequency, issueDate, settlementDate);
  const DSC = DFC - A;
  // N counts coupons from first_coupon through maturity (inclusive).
  const stepsToMaturity = getCouponsRemaining(firstCouponDate, maturityDate, frequency);
  const N = 1 + stepsToMaturity;
  return {
    settlementDate,
    maturityDate,
    issueDate,
    firstCouponDate,
    frequency,
    basis,
    E,
    DFC,
    A,
    DSC,
    N,
  };
}

/**
 * ODDFPRICE short-odd-first-period formula per MS:
 *   price = 100·r/f · DFC/E / (1+y/f)^(DSC/E)
 *         + Σ_{k=2..N} 100·r/f / (1+y/f)^(k-1+DSC/E)
 *         + 100·P/100 / (1+y/f)^(N-1+DSC/E)
 *         − 100·r/f · A/E
 * Compound discount throughout (including the first fractional period).
 * Long-odd first periods (DFC > E) use the same compound sum over
 * quasi-period fractions; we approximate with the same closed form, which
 * matches MS docs when the odd period spans at most two normal periods.
 */
function computeOddFPrice(
  oddCtx: OddFirstContext,
  rate: number,
  yld: number,
  redemption: number,
  frequency: number,
  basis: number,
): number {
  const { E, DFC, A, DSC, N, firstCouponDate, maturityDate, issueDate, settlementDate } = oddCtx;
  const coupon = (100 * rate) / frequency;
  const periodYield = yld / frequency;
  const baseFactor = 1 + periodYield;
  const fractional = DSC / E;

  // Long odd first period: subdivide the odd period into NQ quasi-coupons
  // (each of length E) and sum the MS-documented fractional accruals.
  if (DFC > E) {
    const step = 12 / frequency;
    // Walk backward from first_coupon to find the quasi-coupons inside
    // [issue, first_coupon]. The first boundary at or before issue ends the walk.
    const quasiDates: Date[] = [firstCouponDate];
    let k = 1;
    while (true) {
      const candidate = rollMonthBackward(firstCouponDate, step * k);
      if (candidate.getTime() <= issueDate.getTime()) break;
      quasiDates.unshift(candidate);
      k += 1;
    }
    // quasiDates now = [QC_1, QC_2, ..., QC_NQ, first_coupon].
    const NQ = quasiDates.length;
    // Accrued coupon fractions contributed by each subperiod (DC_i/NL_i).
    // Subperiod 0 spans [issue, QC_1]; subperiod i (i>=1) spans [QC_i, QC_{i+1}].
    const boundaries = [issueDate, ...quasiDates];
    let couponSum = 0;
    let accruedSum = 0;
    for (let i = 0; i < NQ; i += 1) {
      const NLi = getDayCountInPeriod(basis, frequency, boundaries[i], boundaries[i + 1]);
      const DCi = Math.min(
        NLi,
        getDayCountFromStart(basis, frequency, boundaries[i], boundaries[i + 1]),
      );
      const fraction = DCi / NLi;
      couponSum += fraction * coupon;
      // Subperiods entirely before settlement contribute to accrued interest.
      if (boundaries[i + 1].getTime() <= settlementDate.getTime()) {
        accruedSum += fraction * coupon;
      } else if (boundaries[i].getTime() < settlementDate.getTime()) {
        // Settlement lies inside this subperiod: partial accrual.
        const partial = getDayCountFromStart(basis, frequency, boundaries[i], settlementDate);
        accruedSum += (partial / NLi) * coupon;
      }
    }
    // PV of the consolidated first-coupon payment (arriving at firstCouponDate),
    // plus subsequent full regular coupons and redemption.
    let pv = couponSum / Math.pow(baseFactor, fractional);
    for (let j = 2; j <= N; j += 1) {
      pv += coupon / Math.pow(baseFactor, (j - 1) + fractional);
    }
    pv += redemption / Math.pow(baseFactor, (N - 1) + fractional);
    return pv - accruedSum;
  }

  // Short odd first period (DFC <= E): one fractional first coupon.
  let pv = (coupon * DFC / E) / Math.pow(baseFactor, fractional);
  for (let k2 = 2; k2 <= N; k2 += 1) {
    pv += coupon / Math.pow(baseFactor, (k2 - 1) + fractional);
  }
  pv += redemption / Math.pow(baseFactor, (N - 1) + fractional);
  return pv - coupon * (A / E);
}

interface OddLastContext {
  settlementDate: Date;
  maturityDate: Date;
  lastInterestDate: Date;
  frequency: number;
  basis: number;
  // NL = normal period length (360/freq for 30/360, actual for basis 1).
  NL: number;
  // DSM = days last_interest → maturity under basis.
  DSM: number;
  // DSC = days settlement → maturity under basis.
  DSC: number;
  // A = days last_interest → settlement under basis.
  A: number;
  // NQ = number of quasi-coupons strictly between last_interest and maturity.
  NQ: number;
}

function resolveOddLastDates(
  settlementValue: CellValue,
  maturityValue: CellValue,
  lastInterestValue: CellValue,
  frequency: number,
  basis: number,
  ctx: FinancialEvalContext,
): OddLastContext | SpreadsheetError {
  if (frequency !== 1 && frequency !== 2 && frequency !== 4) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  if (!Number.isFinite(basis) || basis < 0 || basis > 4) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  const settlementSerial = getWholeDateSerialArg(settlementValue, ctx);
  if (isError(settlementSerial)) return settlementSerial;
  const maturitySerial = getWholeDateSerialArg(maturityValue, ctx);
  if (isError(maturitySerial)) return maturitySerial;
  const lastSerial = getWholeDateSerialArg(lastInterestValue, ctx);
  if (isError(lastSerial)) return lastSerial;

  if (!(maturitySerial > settlementSerial && settlementSerial > lastSerial)) {
    return new SpreadsheetError(ErrorType.NUM);
  }

  const settlementDate = getUtcDateFromSerial(settlementSerial);
  const maturityDate = getUtcDateFromSerial(maturitySerial);
  const lastInterestDate = getUtcDateFromSerial(lastSerial);

  const step = 12 / frequency;
  // Roll backward from maturity to locate any quasi-coupons inside (last_interest, maturity).
  let NQ = 0;
  let k = 1;
  while (true) {
    const candidate = rollMonthBackward(maturityDate, step * k);
    if (candidate.getTime() <= lastInterestDate.getTime()) break;
    NQ += 1;
    k += 1;
  }
  // NL anchored to the normal period ending at maturity.
  const normalPeriodStart = rollMonthBackward(maturityDate, step);
  const NL = getDayCountInPeriod(basis, frequency, normalPeriodStart, maturityDate);
  const DSM = getDayCountFromStart(basis, frequency, lastInterestDate, maturityDate);
  const DSC = getDayCountFromStart(basis, frequency, settlementDate, maturityDate);
  const A = getDayCountFromStart(basis, frequency, lastInterestDate, settlementDate);
  return { settlementDate, maturityDate, lastInterestDate, frequency, basis, NL, DSM, DSC, A, NQ };
}

/**
 * ODDLPRICE short-odd-last formula per MS (simple-interest discount for the
 * remaining fractional period, matching Excel's last-period convention):
 *   price = (redemption + 100·rate/f · DSM/NL) / (1 + (DSC/NL)·(yld/f))
 *         − 100·rate/f · A/NL
 * For long-odd (NQ>=1) we sum compound-discounted regular quasi-coupons plus
 * the final simple-interest-discounted tail.
 */
function computeOddLPrice(
  oddCtx: OddLastContext,
  rate: number,
  yld: number,
  redemption: number,
  frequency: number,
  basis: number,
): number {
  const { NL, DSM, DSC, A, NQ, maturityDate, lastInterestDate, settlementDate } = oddCtx;
  const coupon = (100 * rate) / frequency;
  const periodYield = yld / frequency;

  if (NQ === 0) {
    // Short odd last period: single cash flow at maturity combining partial
    // coupon and redemption, discounted with simple interest.
    const denom = 1 + (DSC / NL) * periodYield;
    const couponPayment = coupon * (DSM / NL);
    return (redemption + couponPayment) / denom - coupon * (A / NL);
  }

  // Long odd last period: walk through subperiods between last_interest and
  // maturity (NQ quasi-coupon boundaries). Each completed subperiod (before
  // settlement) contributes only to accrued interest; subperiods after
  // settlement contribute discounted cash flows.
  const step = 12 / frequency;
  const quasiDates: Date[] = [];
  for (let k = NQ; k >= 1; k -= 1) {
    quasiDates.push(rollMonthBackward(maturityDate, step * k));
  }
  const boundaries = [lastInterestDate, ...quasiDates, maturityDate];
  // Identify settlement's subperiod index.
  let settleIndex = 0;
  for (let i = 0; i < boundaries.length - 1; i += 1) {
    if (
      boundaries[i].getTime() <= settlementDate.getTime()
      && settlementDate.getTime() < boundaries[i + 1].getTime()
    ) {
      settleIndex = i;
      break;
    }
  }
  // Accrued interest up to settlement.
  let accrued = 0;
  for (let i = 0; i < settleIndex; i += 1) {
    const NLi = getDayCountInPeriod(basis, frequency, boundaries[i], boundaries[i + 1]);
    const DCi = getDayCountFromStart(basis, frequency, boundaries[i], boundaries[i + 1]);
    accrued += (DCi / NLi) * coupon;
  }
  const partial = getDayCountFromStart(
    basis,
    frequency,
    boundaries[settleIndex],
    settlementDate,
  );
  const partialNL = getDayCountInPeriod(
    basis,
    frequency,
    boundaries[settleIndex],
    boundaries[settleIndex + 1],
  );
  accrued += (partial / partialNL) * coupon;

  // DSC for settlement's subperiod (days settle → next boundary under basis).
  const dscSettle = partialNL - partial;
  const fractional = dscSettle / partialNL;

  // Discount each future cash flow. Compound for full periods, simple
  // interest for the fractional tail within the settlement subperiod.
  let pv = 0;
  const baseFactor = 1 + periodYield;
  for (let i = settleIndex + 1; i < boundaries.length; i += 1) {
    const NLi = getDayCountInPeriod(basis, frequency, boundaries[i - 1], boundaries[i]);
    const DCi = getDayCountFromStart(basis, frequency, boundaries[i - 1], boundaries[i]);
    let cashflow = (DCi / NLi) * coupon;
    if (i === boundaries.length - 1) cashflow += redemption;
    const n = (i - settleIndex - 1) + fractional;
    pv += cashflow / Math.pow(baseFactor, n);
  }
  return pv - accrued;
}

function computeOddLYield(
  oddCtx: OddLastContext,
  rate: number,
  pr: number,
  redemption: number,
  frequency: number,
): number | SpreadsheetError {
  const { NL, DSM, DSC, A, NQ } = oddCtx;
  const coupon = (100 * rate) / frequency;
  if (NQ === 0) {
    // Short odd last: closed-form inversion of the simple-interest PRICE.
    const denomPrice = pr + coupon * (A / NL);
    const couponPayment = coupon * (DSM / NL);
    if (denomPrice <= 0 || DSC === 0) return new SpreadsheetError(ErrorType.NUM);
    return ((redemption + couponPayment) / denomPrice - 1) * (frequency * NL / DSC);
  }
  // Long odd last: Newton solve over computeOddLPrice.
  const residual = (y: number) =>
    computeOddLPrice(
      oddCtx,
      rate,
      y,
      redemption,
      frequency,
      oddCtx.basis,
    ) - pr;
  const derivative = (y: number) => {
    const h = 1e-6;
    return (
      computeOddLPrice(oddCtx, rate, y + h, redemption, frequency, oddCtx.basis)
      - computeOddLPrice(oddCtx, rate, y - h, redemption, frequency, oddCtx.basis)
    ) / (2 * h);
  };
  return newtonSolve(residual, derivative, 0.05, { maxIter: 100, tolerance: 1e-8 });
}
