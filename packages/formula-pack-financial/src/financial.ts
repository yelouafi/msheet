import type { CellValue } from "@msheet/core/types";
import type {
  FormulaFunctionDefinition,
  FormulaFunctionParameter,
} from "@msheet/formula/function-definition";
import { SpreadsheetError, ErrorType, isError } from "@msheet/core/errors";
import { coerceToNumeric, coerceScalarToNumeric } from "@msheet/formula/coercion";
import {
  liftUnary,
} from "@msheet/formula/array-lifting";
import { isArrayLikeValue, type FormulaResult } from "@msheet/formula/reference-value";
import {
  defineVectorizedFormulaFunction,
  type VectorizedFormulaFunctionArgument,
} from "@msheet/formula/function-runner";
import {
  type CalendarDate,
  addCalendarMonths,
  buildCalendarDate,
  endOfCalendarMonth,
  getEuropeanThirty360DayCount,
  differenceInSerialDays,
  getCalendarDate,
  getWholeDateSerialArg,
  getYearFraction,
} from "@msheet/formula/date-runtime";
import {
  getCouponsRemaining,
  getDayCountFromStart,
  getDayCountInPeriod,
  getNextCouponDate,
  getPreviousCouponDate,
  isCouponEndOfMonth,
} from "./finance-coupon-schedule";
import { newtonSolve } from "./financial-tvm-follow-ons";

/** ACCRINT old pieces promote either real February end independently. */
function getAccrintThirty360FebEnds(start: CalendarDate, end: CalendarDate): number {
  let d1 = start.day;
  let d2 = end.day;
  if (start.month === 2 && isCouponEndOfMonth(start)) d1 = 30;
  if (d1 === 31) d1 = 30;
  if (end.month === 2 && isCouponEndOfMonth(end)) d2 = 30;
  if (d2 === 31 && d1 >= 30) d2 = 30;
  return (end.year - start.year) * 360 + (end.month - start.month) * 30 + d2 - d1;
}

type FinancialEvalContext = Parameters<FormulaFunctionDefinition["impl"]>[1];
type FinancialFunctionBase = Omit<FormulaFunctionDefinition, "impl" | "parameters">;

function getScalarApproxArg(
  value: CellValue,
  ctx: FinancialEvalContext,
): number | SpreadsheetError {
  const numeric = coerceScalarToNumeric(value, ctx);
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
  }, { resources: ctx.resources });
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
          : parameter.defaultValue as FormulaResult;
      } else if (args[i]?.type === "omitted" && parameter.optional) {
        raw = null;
      } else {
        raw = evaluate(args[i], ctx);
      }
    } else if (parameter.defaultValue !== undefined) {
      raw = typeof parameter.defaultValue === "number"
        ? ctx.numeric.fromNumber(parameter.defaultValue)
        : parameter.defaultValue as FormulaResult;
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
    const numeric = coerceScalarToNumeric(value, ctx);
    if (isError(numeric)) return numeric;
    return ctx.numeric.toApproxNumber(numeric);
  }
  const numeric = coerceScalarToNumeric(value, ctx);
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

  const start = getCalendarDate(settlementSerial);
  const end = getCalendarDate(maturitySerial);
  return {
    yearFraction: getYearFraction(start, end, basis),
    days: differenceInSerialDays(start, end),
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
  settlementDate: CalendarDate;
  maturityDate: CalendarDate;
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
    settlementDate: getCalendarDate(settlementSerial),
    maturityDate: getCalendarDate(maturitySerial),
  };
}

function couponDateToSerial(date: CalendarDate): number {
  return date.serial;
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
              const numeric = coerceScalarToNumeric(cell, ctx);
              if (isError(numeric)) return numeric;
              rates.push(ctx.numeric.toApproxNumber(numeric));
            }
          }
          return null;
        }
        if (scheduleResult === null || scheduleResult === "") return null;
        const numeric = coerceToNumeric(scheduleResult, ctx);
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
      let days: number;
      if (basis === 1) {
        // COUP-EOM rule 3 is specific to COUPDAYS, not pricing's E.
        const maturityDate = ctxResolved.maturityDate;
        const months = 12 / (frequency as number);
        const periodEnd = isCouponEndOfMonth(maturityDate)
          ? addCalendarMonths(prev, months)
          : buildCalendarDate(prev.year, prev.month + months, prev.day);
        days = differenceInSerialDays(prev, periodEnd);
      } else {
        const next = getNextCouponDate(ctxResolved.settlementDate, ctxResolved.maturityDate, frequency as number);
        days = getDayCountInPeriod(basis as number, frequency as number, prev, next);
      }
      return toFiniteNumericResult(days, ctx);
    },
  ),
  defineVectorizedFinancialFunction(
    {
      id: "coupdaysnc",
      canonicalName: "COUPDAYSNC",
      category: "financial",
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
      // Rule 5: US 30/360 uses the canonical period minus accrued days.
      // Basis 1 subtracts actual serial intervals: (next - prev) - (settle - prev).
      const days = basis === 0 || basis === 1
        ? getDayCountInPeriod(basis as number, frequency as number, prev, next)
          - getDayCountFromStart(basis as number, frequency as number, prev, ctxResolved.settlementDate)
        : basis === 4
          ? getEuropeanThirty360DayCount(ctxResolved.settlementDate, next)
          : differenceInSerialDays(ctxResolved.settlementDate, next);
      return toFiniteNumericResult(days, ctx);
    },
  ),
  defineVectorizedFinancialFunction(
    {
      id: "coupncd",
      canonicalName: "COUPNCD",
      category: "financial",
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
      if ([issueSerial, firstSerial, settleSerial].some(serial =>
        !Number.isFinite(serial) || !(serial >= 1) || serial > 2_958_465)) {
        return new SpreadsheetError(ErrorType.NUM);
      }
      const issueDate = getCalendarDate(issueSerial);
      const first = getCalendarDate(firstSerial);
      const settle = getCalendarDate(settleSerial);
      const freq = frequency as number;
      const dayBasis = basis as number;
      const cm = (calcMethod as number) !== 0;
      const late = cm && settle.serial > first.serial;
      const months = 12 / freq;
      const eom = isCouponEndOfMonth(first);
      // EOM is fixed by first_interest. Every roll starts at the previous result,
      // so a non-EOM day clamped by February stays clamped on subsequent rolls.
      const step = (date: CalendarDate, direction: number): CalendarDate => eom
        ? endOfCalendarMonth(date, direction * months)
        : addCalendarMonths(date, direction * months);
      const p0 = step(first, -1);
      if ((!late || dayBasis === 1) && !(p0.serial >= 1)) {
        return new SpreadsheetError(ErrorType.NUM);
      }
      const numerator = (start: CalendarDate, end: CalendarDate): number =>
        getDayCountFromStart(dayBasis, freq, start, end);
      const oldDenominator = (p: CalendarDate, n: CalendarDate): number => {
        switch (dayBasis) {
          case 0:
          case 2: return getAccrintThirty360FebEnds(p, n);
          case 1: return n.serial - p.serial;
          case 3: return 365 / freq;
          default: return getEuropeanThirty360DayCount(p, n);
        }
      };

      let n = p0;
      if (late) {
        n = first;
        for (;;) {
          const nx = step(n, 1);
          // Even fixed-denominator bases require this next coupon to exist.
          if (!(nx.serial <= 2_958_465)) return new SpreadsheetError(ErrorType.NUM);
          if (nx.serial >= settle.serial) break;
          n = nx;
        }
      }
      const start = issueDate.serial > n.serial ? issueDate : n;
      // Excel uses the period before first_interest for both A0 and S (basis 1).
      const denominator = getDayCountInPeriod(dayBasis, freq, p0, first);
      let accrual = numerator(start, settle) / denominator;
      while (n.serial > issueDate.serial) {
        const p = step(n, -1);
        if (!(p.serial >= 1)) return new SpreadsheetError(ErrorType.NUM);
        if (p.serial >= issueDate.serial) {
          if (cm) accrual += 1;
        } else {
          accrual += numerator(issueDate, n) / oldDenominator(p, n);
        }
        n = p;
      }
      return toFiniteNumericResult((par as number) * (rate as number) / freq * accrual, ctx);
    },
  ),
  defineVectorizedFinancialFunction(
    {
      id: "accrintm",
      canonicalName: "ACCRINTM",
      category: "financial",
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
      const start = getCalendarDate(issueSerial);
      const end = getCalendarDate(settleSerial);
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
      );
      return toFiniteNumericResult(result, ctx);
    },
  ),
  defineScalarFinancialFunction(
    {
      id: "oddfyield",
      canonicalName: "ODDFYIELD",
      category: "financial",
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
      const solution = solveOddFYield(resolved, rate as number, pr as number, redemption as number, frequency as number);
      if (isError(solution)) return solution;
      return toFiniteNumericResult(solution, ctx);
    },
  ),
  defineScalarFinancialFunction(
    {
      id: "oddlprice",
      canonicalName: "ODDLPRICE",
      category: "financial",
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
      );
      return toFiniteNumericResult(result, ctx);
    },
  ),
  defineScalarFinancialFunction(
    {
      id: "oddlyield",
      canonicalName: "ODDLYIELD",
      category: "financial",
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
  settlementDate: CalendarDate,
  maturityDate: CalendarDate,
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
  settlementDate: CalendarDate,
  maturityDate: CalendarDate,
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
  settlementDate: CalendarDate,
  maturityDate: CalendarDate,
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
  const issueDate = getCalendarDate(issueSerial);
  const settlementDate = getCalendarDate(settlementSerial);
  const maturityDate = getCalendarDate(maturitySerial);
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

/** Odd coupons validate only the dates their algorithm actually computes. */
function isOddDateInRange(serial: number): boolean {
  return serial >= 1 && serial <= 2958465;
}

function nonnegative(value: number): number {
  return Math.max(value, 0);
}

/** Count direct-schedule coupons using an already validated previous coupon. */
function oddCouponCount(previous: CalendarDate, anchor: CalendarDate, frequency: number): number {
  return ((anchor.year - previous.year) * 12 + anchor.month - previous.month) / (12 / frequency);
}

interface OddFirstContext {
  accrued: number;
  firstFraction: number;
  tau: number;
  quasiCount: number;
  coupons: number;
}

/** Excel's long-first quasi count uses iterative rolls and its own EOM rule. */
function oddFirstQuasiCount(first: CalendarDate, settlement: CalendarDate, frequency: number): number {
  const eomFirst = isCouponEndOfMonth(first);
  const useEom = !eomFirst && first.month !== 2 && first.day > 28
    ? isCouponEndOfMonth(settlement) : eomFirst;
  const start = useEom ? endOfCalendarMonth(settlement, 0) : settlement;
  let count = settlement.serial < start.serial ? 1 : 0;
  const roll = (date: CalendarDate) => useEom
    ? endOfCalendarMonth(date, 12 / frequency) : addCalendarMonths(date, 12 / frequency);
  let date = roll(start);
  while (date.serial < first.serial) {
    date = roll(date);
    count += 1;
  }
  return count;
}

function resolveOddFirstDates(
  settlementValue: CellValue,
  maturityValue: CellValue,
  issueValue: CellValue,
  firstCouponValue: CellValue,
  frequency: number,
  basis: number,
  ctx: FinancialEvalContext,
): OddFirstContext | SpreadsheetError {
  if (frequency !== 1 && frequency !== 2 && frequency !== 4) return new SpreadsheetError(ErrorType.NUM);
  if (!Number.isFinite(basis) || basis < 0 || basis > 4) return new SpreadsheetError(ErrorType.NUM);
  const settlementSerial = getWholeDateSerialArg(settlementValue, ctx);
  if (isError(settlementSerial)) return settlementSerial;
  const maturitySerial = getWholeDateSerialArg(maturityValue, ctx);
  if (isError(maturitySerial)) return maturitySerial;
  const issueSerial = getWholeDateSerialArg(issueValue, ctx);
  if (isError(issueSerial)) return issueSerial;
  const firstSerial = getWholeDateSerialArg(firstCouponValue, ctx);
  if (isError(firstSerial)) return firstSerial;
  if ([settlementSerial, maturitySerial, issueSerial, firstSerial].some(serial => !isOddDateInRange(serial))) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  if (!(maturitySerial > firstSerial && firstSerial > settlementSerial && settlementSerial > issueSerial)) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  const settlement = getCalendarDate(settlementSerial);
  const maturity = getCalendarDate(maturitySerial);
  const issue = getCalendarDate(issueSerial);
  const first = getCalendarDate(firstSerial);
  const firstPrevious = getPreviousCouponDate(first, maturity, frequency);
  if (!isOddDateInRange(firstPrevious.serial) || firstPrevious.serial !== firstSerial) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  // These lookups are required even when the basis uses a fixed E.
  const previous = getPreviousCouponDate(settlement, first, frequency);
  const next = getNextCouponDate(settlement, first, frequency);
  if (!isOddDateInRange(previous.serial) || !isOddDateInRange(next.serial)) return new SpreadsheetError(ErrorType.NUM);
  const E = getDayCountInPeriod(basis, frequency, previous, next);
  const N = (a: CalendarDate, b: CalendarDate) => getDayCountFromStart(basis, frequency, a, b);
  const DFC = nonnegative(N(issue, first));
  if (DFC === E) return new SpreadsheetError(ErrorType.NUM);
  if (DFC < E) {
    const countPrevious = getPreviousCouponDate(settlement, maturity, frequency);
    if (!isOddDateInRange(countPrevious.serial)) return new SpreadsheetError(ErrorType.NUM);
    return {
      accrued: nonnegative(N(issue, settlement)) / E,
      firstFraction: DFC / E, tau: nonnegative(N(settlement, first)) / E,
      quasiCount: 0, coupons: oddCouponCount(countPrevious, maturity, frequency) - 1,
    };
  }
  const issuePrevious = getPreviousCouponDate(issue, first, frequency);
  if (!isOddDateInRange(issuePrevious.serial)) return new SpreadsheetError(ErrorType.NUM);
  const nc = oddCouponCount(issuePrevious, first, frequency);
  let late = first;
  let dcnl = 0;
  let anl = 0;
  for (let idx = nc; idx >= 1; idx -= 1) {
    const early = addCalendarMonths(late, -12 / frequency);
    if (!isOddDateInRange(early.serial)) return new SpreadsheetError(ErrorType.NUM);
    const nl = basis === 1 ? nonnegative(N(early, late)) : E;
    const dci = idx > 1 ? nl : nonnegative(N(issue, late));
    const a = nonnegative(N(issue.serial > early.serial ? issue : early, settlement.serial < late.serial ? settlement : late));
    dcnl += dci / nl;
    anl += a / nl;
    late = early;
  }
  const DSC = basis === 2 || basis === 3
    ? nonnegative(N(settlement, next)) : E - N(previous, settlement);
  return {
    accrued: anl, firstFraction: dcnl, tau: DSC / E,
    quasiCount: oddFirstQuasiCount(first, settlement, frequency),
    coupons: oddCouponCount(firstPrevious, maturity, frequency),
  };
}

function computeOddFPrice(
  oddCtx: OddFirstContext,
  rate: number,
  yld: number,
  redemption: number,
  frequency: number,
): number {
  const {accrued, firstFraction, tau, quasiCount, coupons} = oddCtx;
  const x = 1 + yld / frequency;
  const exponent = quasiCount + tau;
  const price = redemption / Math.pow(x, exponent + coupons);
  // Zero coupons contribute exactly zero even when discount factors underflow.
  if (rate === 0) return price;
  let couponPrice = firstFraction / Math.pow(x, exponent);
  for (let k = 1; k <= coupons; k += 1) couponPrice += 1 / Math.pow(x, k + exponent);
  // Net the coupon fractions before scaling to avoid Infinity - Infinity for
  // large finite rates. An infinite discounted price stays above any target.
  return price + rate * ((100 / frequency) * (couponPrice - accrued));
}

/** Monotone search over an approximation of Excel's search, fitted to probes. */
function solveOddFYield(
  oddCtx: OddFirstContext, rate: number, price: number, redemption: number, frequency: number,
): number | SpreadsheetError {
  // Approximate Excel's search with x = 1 + y/f > 0.2, fitted to probes:
  // Excel found roots at x >= 0.249 (1000@f2, 500@f1, 1000@f4), but
  // returned #NUM! at x <= 0.158 (1e6@f2, 1e4@f4, 1e6@f4).
  // The retained upper bound of 1e10 is msheet-defined (a known divergence).
  let low = (-0.8 + Number.EPSILON) * frequency;
  let high = 1e10;
  const residual = (y: number) => computeOddFPrice(oddCtx, rate, y, redemption, frequency) - price;
  if (!(residual(low) >= 0) || !(residual(high) <= 0)) return new SpreadsheetError(ErrorType.NUM);
  while (high - low > 1e-12) {
    const mid = (low + high) / 2;
    if (mid === low || mid === high) break;
    if (residual(mid) > 0) low = mid;
    else high = mid;
  }
  return (low + high) / 2;
}

/** US 30/360 with either real February end and every 31st promoted to 30. */
function oddLastThirty360BothEnds(start: CalendarDate, end: CalendarDate): number {
  const d1 = start.day === 31 || (start.month === 2 && isCouponEndOfMonth(start)) ? 30 : start.day;
  const d2 = end.day === 31 || (end.month === 2 && isCouponEndOfMonth(end)) ? 30 : end.day;
  return (end.year - start.year) * 360 + (end.month - start.month) * 30 + d2 - d1;
}

interface OddLastContext {
  dcnl: number;
  anl: number;
  dscnl: number;
}

function resolveOddLastDates(
  settlementValue: CellValue,
  maturityValue: CellValue,
  lastInterestValue: CellValue,
  frequency: number,
  basis: number,
  ctx: FinancialEvalContext,
): OddLastContext | SpreadsheetError {
  if (frequency !== 1 && frequency !== 2 && frequency !== 4) return new SpreadsheetError(ErrorType.NUM);
  if (!Number.isFinite(basis) || basis < 0 || basis > 4) return new SpreadsheetError(ErrorType.NUM);
  const settlementSerial = getWholeDateSerialArg(settlementValue, ctx);
  if (isError(settlementSerial)) return settlementSerial;
  const maturitySerial = getWholeDateSerialArg(maturityValue, ctx);
  if (isError(maturitySerial)) return maturitySerial;
  const lastSerial = getWholeDateSerialArg(lastInterestValue, ctx);
  if (isError(lastSerial)) return lastSerial;
  if ([settlementSerial, maturitySerial, lastSerial].some(serial => !isOddDateInRange(serial))) return new SpreadsheetError(ErrorType.NUM);
  if (!(maturitySerial > settlementSerial && settlementSerial > lastSerial)) return new SpreadsheetError(ErrorType.NUM);
  const settlement = getCalendarDate(settlementSerial);
  const maturity = getCalendarDate(maturitySerial);
  const last = getCalendarDate(lastSerial);
  const previous = getPreviousCouponDate(last, maturity, frequency);
  if (!isOddDateInRange(previous.serial)) return new SpreadsheetError(ErrorType.NUM);
  const nc = oddCouponCount(previous, maturity, frequency);
  const N = (a: CalendarDate, b: CalendarDate) => getDayCountFromStart(basis, frequency, a, b);
  const piece = basis === 0 ? oddLastThirty360BothEnds : N;
  let early = last;
  let dcnl = 0;
  let anl = 0;
  let dscnl = 0;
  for (let idx = 1; idx <= nc; idx += 1) {
    const late = addCalendarMonths(early, 12 / frequency);
    if (!isOddDateInRange(late.serial)) return new SpreadsheetError(ErrorType.NUM);
    const nl = nonnegative(piece(early, late));
    const dci = idx < nc ? nl : nonnegative(piece(early, maturity));
    const a = late.serial < settlementSerial ? dci : early.serial < settlementSerial ? nonnegative(N(early, settlement)) : 0;
    const dsc = nonnegative(N(settlementSerial > early.serial ? settlement : early, maturitySerial < late.serial ? maturity : late));
    dcnl += dci / nl;
    anl += a / nl;
    dscnl += dsc / nl;
    early = late;
  }
  return {dcnl, anl, dscnl};
}

function computeOddLPrice(
  oddCtx: OddLastContext, rate: number, yld: number, redemption: number, frequency: number,
): number {
  const {dcnl, anl, dscnl} = oddCtx;
  const coupon = 100 * rate / frequency;
  return (dcnl * coupon + redemption) / (dscnl * yld / frequency + 1) - anl * coupon;
}

function computeOddLYield(
  oddCtx: OddLastContext, rate: number, price: number, redemption: number, frequency: number,
): number {
  const {dcnl, anl, dscnl} = oddCtx;
  if (dscnl === 0) return 0;
  const coupon = 100 * rate / frequency;
  const accruedPrice = anl * coupon + price;
  return ((dcnl * coupon + redemption) - accruedPrice) / accruedPrice * frequency / dscnl;
}
