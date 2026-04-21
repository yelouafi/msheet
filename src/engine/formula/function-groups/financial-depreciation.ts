import type { CellValue } from "../../core/types";
import type {
  FormulaFunctionDefinition,
  FormulaFunctionParameter,
} from "../function-definition";
import { SpreadsheetError, ErrorType, isError } from "../../core/errors";
import { coerceScalarToNumeric, isTruthyValue } from "../coercion";
import { isArrayLikeValue, type FormulaResult } from "../reference-value";
import {
  createVectorizedFunctionImplementation,
  defineVectorizedFormulaFunction,
  type VectorizedFormulaFunctionArgument,
} from "../function-runner";
import {
  getUtcDateFromSerial,
  getWholeDateSerialArg,
  getYearFraction,
} from "./date";

type FinancialEvalContext = Parameters<FormulaFunctionDefinition["impl"]>[1];
type FinancialDepreciationFunctionBase = Omit<FormulaFunctionDefinition, "impl" | "parameters">;

function toFiniteNumericResult(
  value: number,
  ctx: FinancialEvalContext,
): CellValue {
  if (!Number.isFinite(value)) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  return ctx.numeric.fromNumber(value);
}

function defineVectorizedFinancialDepreciationFunction(
  definition: FinancialDepreciationFunctionBase & {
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

/**
 * Scalar-only adapter for 7+-argument functions (AMORDEGRC, AMORLINC). The
 * shared vectorized helpers top out at 6 params; these functions are rare
 * enough that Excel's documented scalar-call convention (top-left of any
 * accidental array argument) is sufficient.
 */
function defineScalarFinancialDepreciationFunction(
  definition: FinancialDepreciationFunctionBase & {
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
      const requiredCount = parameters.filter(
        (p) => !p.optional && p.defaultValue === undefined,
      ).length;
      if (args.length < requiredCount || args.length > parameters.length) {
        return new SpreadsheetError(ErrorType.VALUE);
      }
      const resolved: VectorizedFormulaFunctionArgument[] = [];
      for (let i = 0; i < parameters.length; i += 1) {
        const p = parameters[i];
        let raw: FormulaResult;
        if (i < args.length) {
          if (args[i]?.type === "omitted" && p.defaultValue !== undefined) {
            raw = typeof p.defaultValue === "number"
              ? ctx.numeric.fromNumber(p.defaultValue)
              : p.defaultValue;
          } else if (args[i]?.type === "omitted" && p.optional) {
            raw = null;
          } else {
            raw = evaluate(args[i], ctx);
          }
        } else if (p.defaultValue !== undefined) {
          raw = typeof p.defaultValue === "number"
            ? ctx.numeric.fromNumber(p.defaultValue)
            : p.defaultValue;
        } else {
          raw = null;
        }
        if (isError(raw)) return raw;
        let scalar: CellValue;
        if (isArrayLikeValue(raw)) {
          scalar = raw.values[0]?.[0] ?? null;
        } else {
          scalar = raw as CellValue;
        }
        const kind = p.kind ?? "scalar";
        if (kind === "scalar") {
          resolved.push(scalar);
          continue;
        }
        if (kind === "strict-approx-number") {
          if (typeof scalar === "boolean" || typeof scalar === "string") {
            return new SpreadsheetError(ErrorType.VALUE);
          }
          const numeric = coerceScalarToNumeric(scalar, ctx.numeric);
          if (isError(numeric)) return numeric;
          resolved.push(ctx.numeric.toApproxNumber(numeric));
          continue;
        }
        const numeric = coerceScalarToNumeric(scalar, ctx.numeric);
        if (isError(numeric)) return numeric;
        switch (kind) {
          case "approx-number":
            resolved.push(ctx.numeric.toApproxNumber(numeric));
            break;
          case "count":
            resolved.push(Math.trunc(ctx.numeric.toApproxNumber(numeric)));
            break;
          default:
            resolved.push(scalar);
        }
      }
      return implementation(resolved, ctx);
    },
  };
}

/**
 * Compute depreciation for the requested period under Excel's DB
 * (fixed-declining-balance) semantics.
 */
function computeDb(
  cost: number,
  salvage: number,
  life: number,
  period: number,
  month: number,
): number | SpreadsheetError {
  if (
    cost < 0 ||
    salvage < 0 ||
    life <= 0 ||
    period <= 0 ||
    month < 1 ||
    month > 12
  ) {
    return new SpreadsheetError(ErrorType.NUM);
  }

  // Excel truncates period to an integer for the period-index check.
  const periodIndex = Math.floor(period);
  if (periodIndex < 1) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  const lifeIndex = Math.floor(life);
  // Allow periodIndex up to lifeIndex; plus one additional partial period when month < 12.
  const maxPeriod = month < 12 ? lifeIndex + 1 : lifeIndex;
  if (periodIndex > maxPeriod) {
    return new SpreadsheetError(ErrorType.NUM);
  }

  if (cost === 0) {
    return 0;
  }
  if (salvage >= cost) {
    return 0;
  }

  const rawRate = 1 - Math.pow(salvage / cost, 1 / life);
  if (!Number.isFinite(rawRate)) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  // Excel rounds the DB rate to exactly three decimals.
  const rate = Math.round(rawRate * 1000) / 1000;

  // Walk forward through the periods, tracking the cumulative depreciation so
  // that the clamping behavior mirrors Excel's iterative bookkeeping.
  let accumulated = 0;
  for (let k = 1; k <= periodIndex; k++) {
    let deprec: number;
    if (k === 1) {
      deprec = (cost * rate * month) / 12;
    } else if (k <= lifeIndex) {
      deprec = (cost - accumulated) * rate;
    } else {
      // k === lifeIndex + 1 (only reachable when month < 12).
      deprec = ((cost - accumulated) * rate * (12 - month)) / 12;
    }
    if (k === periodIndex) {
      return deprec;
    }
    accumulated += deprec;
  }
  // Unreachable, but keep the type system happy.
  return 0;
}

/**
 * Compute depreciation for a single period under Excel's DDB semantics,
 * iterating with a salvage floor so the running book value never dips below
 * `salvage`.
 */
function computeDdb(
  cost: number,
  salvage: number,
  life: number,
  period: number,
  factor: number,
): number | SpreadsheetError {
  if (
    cost < 0 ||
    salvage < 0 ||
    life <= 0 ||
    period <= 0 ||
    factor <= 0
  ) {
    return new SpreadsheetError(ErrorType.NUM);
  }

  const periodIndex = Math.floor(period);
  if (periodIndex < 1) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  // Excel returns 0 once the depreciation has been fully realized. Period
  // beyond life is still a valid call but yields 0 (book value already at
  // salvage).
  if (periodIndex > Math.ceil(life)) {
    return 0;
  }

  if (cost === 0 || salvage >= cost) {
    return 0;
  }

  const rate = factor / life;
  let book = cost;
  for (let k = 1; k <= periodIndex; k++) {
    let deprec = book * rate;
    if (book - deprec < salvage) {
      deprec = Math.max(0, book - salvage);
    }
    if (k === periodIndex) {
      return deprec;
    }
    book -= deprec;
  }
  return 0;
}

/**
 * Compute the depreciation accumulated between `start` and `end` (both
 * fractional) under Excel's VDB semantics. Handles the switch-to-straight-line
 * crossover unless `noSwitch` is `true`.
 */
function computeVdb(
  cost: number,
  salvage: number,
  life: number,
  start: number,
  end: number,
  factor: number,
  noSwitch: boolean,
): number | SpreadsheetError {
  if (
    cost < 0 ||
    salvage < 0 ||
    life <= 0 ||
    start < 0 ||
    end < start ||
    factor <= 0
  ) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  if (end > life) {
    // Excel caps the end_period at life.
    end = life;
    if (end < start) {
      return new SpreadsheetError(ErrorType.NUM);
    }
  }
  if (start === end) {
    return 0;
  }
  if (cost === 0 || salvage >= cost) {
    return 0;
  }

  const rate = factor / life;
  const firstPeriod = Math.floor(start) + 1;
  const lastPeriod = Math.ceil(end);

  if (noSwitch) {
    // Pure declining-balance: no switch to straight-line. The salvage floor
    // is still applied so the running book value never goes below salvage
    // (matching Excel's documented DDB clamping behavior).
    let book = cost;
    // Advance the book value past the periods preceding the integration slice.
    for (let k = 1; k < firstPeriod; k++) {
      let deprec = book * rate;
      if (book - deprec < salvage) {
        deprec = Math.max(0, book - salvage);
      }
      book -= deprec;
    }
    let total = 0;
    for (let k = firstPeriod; k <= lastPeriod; k++) {
      let fullDeprec = book * rate;
      if (book - fullDeprec < salvage) {
        fullDeprec = Math.max(0, book - salvage);
      }
      const sliceStart = Math.max(start, k - 1);
      const sliceEnd = Math.min(end, k);
      const slice = Math.max(0, sliceEnd - sliceStart);
      total += fullDeprec * slice;
      book -= fullDeprec;
    }
    return total;
  }

  // Default path: switch to straight-line when the SL amount for the remaining
  // book value exceeds the declining-balance amount. Once the switch happens,
  // the remaining periods use a constant SL amount.
  let book = cost;
  let switched = false;
  let slAmount = 0;
  // Advance the book value past the periods preceding the integration slice.
  for (let k = 1; k < firstPeriod; k++) {
    let deprec: number;
    const remainingPeriods = life - (k - 1);
    const slCandidate = remainingPeriods > 0 ? (book - salvage) / remainingPeriods : 0;
    const dbCandidate = book * rate;
    if (!switched && slCandidate > dbCandidate) {
      switched = true;
      slAmount = slCandidate;
    }
    if (switched) {
      deprec = slAmount;
    } else {
      deprec = dbCandidate;
      if (book - deprec < salvage) {
        deprec = Math.max(0, book - salvage);
      }
    }
    book -= deprec;
  }

  let total = 0;
  for (let k = firstPeriod; k <= lastPeriod; k++) {
    let fullDeprec: number;
    const remainingPeriods = life - (k - 1);
    const slCandidate = remainingPeriods > 0 ? (book - salvage) / remainingPeriods : 0;
    const dbCandidate = book * rate;
    if (!switched && slCandidate > dbCandidate) {
      switched = true;
      slAmount = slCandidate;
    }
    if (switched) {
      fullDeprec = slAmount;
    } else {
      fullDeprec = dbCandidate;
      if (book - fullDeprec < salvage) {
        fullDeprec = Math.max(0, book - salvage);
      }
    }
    const sliceStart = Math.max(start, k - 1);
    const sliceEnd = Math.min(end, k);
    const slice = Math.max(0, sliceEnd - sliceStart);
    total += fullDeprec * slice;
    book -= fullDeprec;
  }
  return total;
}

export const FINANCIAL_DEPRECIATION_FUNCTIONS: FormulaFunctionDefinition[] = [
  defineVectorizedFinancialDepreciationFunction(
    {
      id: "db",
      canonicalName: "DB",
      category: "financial",
      localizedNames: {
        en: ["DB"],
        fr: ["DB"],
      },
      parameters: [
        { kind: "approx-number" },
        { kind: "approx-number" },
        { kind: "approx-number" },
        { kind: "approx-number" },
        { kind: "approx-number", optional: true, defaultValue: 12 },
      ],
    },
    ([cost, salvage, life, period, month], ctx) => {
      const result = computeDb(
        cost as number,
        salvage as number,
        life as number,
        period as number,
        month as number,
      );
      if (typeof result !== "number") return result;
      return toFiniteNumericResult(result, ctx);
    },
  ),
  defineVectorizedFinancialDepreciationFunction(
    {
      id: "ddb",
      canonicalName: "DDB",
      category: "financial",
      localizedNames: {
        en: ["DDB"],
        fr: ["DDB"],
      },
      parameters: [
        { kind: "approx-number" },
        { kind: "approx-number" },
        { kind: "approx-number" },
        { kind: "approx-number" },
        { kind: "approx-number", optional: true, defaultValue: 2 },
      ],
    },
    ([cost, salvage, life, period, factor], ctx) => {
      const result = computeDdb(
        cost as number,
        salvage as number,
        life as number,
        period as number,
        factor as number,
      );
      if (typeof result !== "number") return result;
      return toFiniteNumericResult(result, ctx);
    },
  ),
  {
    id: "vdb",
    canonicalName: "VDB",
    category: "financial",
    localizedNames: {
      en: ["VDB"],
      fr: ["VDB"],
    },
    impl: (args, ctx, evaluate) => {
      if (args.length < 5 || args.length > 7) {
        return new SpreadsheetError(ErrorType.VALUE);
      }
      let noSwitchValue = false;
      if (args.length >= 7) {
        const noSwitchArg = evaluate(args[6], ctx);
        // `no_switch` is a scalar boolean flag; collapse arrays by taking the
        // top-left cell's truthiness (matches Excel's general scalar-coercion
        // fallback for non-array args).
        if (isError(noSwitchArg)) return noSwitchArg;
        noSwitchValue = isTruthyValue(noSwitchArg, ctx.numeric);
      }

      const vectorizedVdbImplementation = createVectorizedFunctionImplementation({
        parameters: [
          { kind: "approx-number" },
          { kind: "approx-number" },
          { kind: "approx-number" },
          { kind: "approx-number" },
          { kind: "approx-number" },
          { kind: "approx-number", optional: true, defaultValue: 2 },
        ],
        implementation: ([cost, salvage, life, startPeriod, endPeriod, factor], innerCtx) => {
          const result = computeVdb(
            cost as number,
            salvage as number,
            life as number,
            startPeriod as number,
            endPeriod as number,
            factor as number,
            noSwitchValue,
          );
          if (typeof result !== "number") return result;
          return toFiniteNumericResult(result, innerCtx);
        },
      });

      return vectorizedVdbImplementation(args.slice(0, 6), ctx, evaluate);
    },
  },
  defineScalarFinancialDepreciationFunction(
    {
      id: "amordegrc",
      canonicalName: "AMORDEGRC",
      category: "financial",
      localizedNames: {
        en: ["AMORDEGRC"],
        fr: ["AMORDEGRC"],
      },
      parameters: [
        { kind: "strict-approx-number" },
        {},
        {},
        { kind: "strict-approx-number" },
        { kind: "count" },
        { kind: "strict-approx-number" },
        { kind: "count", optional: true, defaultValue: 0 },
      ],
    },
    ([cost, datePurchased, firstPeriod, salvage, period, rate, basis], ctx) => {
      const result = computeAmorDegrc(
        cost as number,
        datePurchased as CellValue,
        firstPeriod as CellValue,
        salvage as number,
        period as number,
        rate as number,
        basis as number,
        ctx,
      );
      if (typeof result !== "number") return result;
      return toFiniteNumericResult(result, ctx);
    },
  ),
  defineScalarFinancialDepreciationFunction(
    {
      id: "amorlinc",
      canonicalName: "AMORLINC",
      category: "financial",
      localizedNames: {
        en: ["AMORLINC"],
        fr: ["AMORLINC"],
      },
      parameters: [
        { kind: "strict-approx-number" },
        {},
        {},
        { kind: "strict-approx-number" },
        { kind: "count" },
        { kind: "strict-approx-number" },
        { kind: "count", optional: true, defaultValue: 0 },
      ],
    },
    ([cost, datePurchased, firstPeriod, salvage, period, rate, basis], ctx) => {
      const result = computeAmorLinc(
        cost as number,
        datePurchased as CellValue,
        firstPeriod as CellValue,
        salvage as number,
        period as number,
        rate as number,
        basis as number,
        ctx,
      );
      if (typeof result !== "number") return result;
      return toFiniteNumericResult(result, ctx);
    },
  ),
];

/**
 * French-fiscal accelerated depreciation. Life = 1/rate; MS defines
 * coefficients only for life ∈ [3,5) → 1.5, [5,7) → 2, life > 6 → 2.5.
 * Values in the gaps (0,3) or (4,5] return #NUM!. AMORDEGRC uses basis
 * 0/1/3/4 (not 2) with the same day-count conventions as AMORLINC.
 *
 * Each period's depreciation is floored to an integer (Excel's
 * documented behavior); final two periods accelerate to 50/50 of the
 * remaining depreciable amount.
 */
function computeAmorDegrc(
  cost: number,
  datePurchasedValue: CellValue,
  firstPeriodValue: CellValue,
  salvage: number,
  period: number,
  rate: number,
  basis: number,
  ctx: Parameters<FormulaFunctionDefinition["impl"]>[1],
): number | SpreadsheetError {
  if (cost <= 0 || salvage < 0 || rate <= 0 || period < 0) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  if (basis === 2 || !Number.isFinite(basis) || basis < 0 || basis > 4) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  const life = 1 / rate;
  const coefficient = lifeCoefficient(life);
  if (coefficient === null) return new SpreadsheetError(ErrorType.NUM);

  const purchaseSerial = getWholeDateSerialArg(datePurchasedValue, ctx);
  if (isError(purchaseSerial)) return purchaseSerial;
  const firstSerial = getWholeDateSerialArg(firstPeriodValue, ctx);
  if (isError(firstSerial)) return firstSerial;
  if (purchaseSerial > firstSerial) return new SpreadsheetError(ErrorType.NUM);

  const purchaseDate = getUtcDateFromSerial(purchaseSerial);
  const firstPeriodDate = getUtcDateFromSerial(firstSerial);
  const firstFraction = getYearFraction(purchaseDate, firstPeriodDate, basis);
  const effectiveRate = rate * coefficient;

  let remaining = cost;
  const periodIndex = Math.floor(period);
  let penultimateApplied = false;
  // Period 0 = first prorated period; subsequent periods apply effectiveRate
  // to the running book value. Excel rounds each result via floor (approxFloor).
  // Excel's final-two-period acceleration: once applying the normal deprec
  // would leave so little depreciable room that the next period's normal
  // deprec would overshoot salvage, take 50% of the remaining depreciable
  // amount this period (penultimate) and 100% of the residual next period.
  for (let p = 0; ; p += 1) {
    const remainingDepreciable = Math.max(0, remaining - salvage);
    if (remainingDepreciable <= 0) return 0;

    let dep: number;
    if (penultimateApplied) {
      dep = remainingDepreciable;
    } else {
      const normalDep = p === 0
        ? Math.floor(cost * effectiveRate * firstFraction)
        : Math.floor(remaining * effectiveRate);
      const bookAfter = remaining - normalDep;
      const nextDep = Math.floor(bookAfter * effectiveRate);
      const overshoot = bookAfter - salvage < nextDep || nextDep <= 0;
      if (overshoot && normalDep < remainingDepreciable) {
        dep = Math.floor(remainingDepreciable / 2);
        penultimateApplied = true;
      } else if (normalDep > remainingDepreciable) {
        dep = remainingDepreciable;
      } else {
        dep = normalDep;
      }
    }

    if (p === periodIndex) return dep;
    remaining -= dep;
    if (dep <= 0) return 0;
    if (p > 1000) return new SpreadsheetError(ErrorType.NUM);
  }
}

/**
 * French-fiscal linear depreciation. Annual amount = cost · rate (not
 * (cost − salvage) · rate — MS docs pin this against the raw cost).
 * First period is prorated by the year-fraction from date_purchased to
 * first_period under the selected basis. Depreciation stops when the
 * remaining book value hits salvage; the final period delivers exactly
 * the residual.
 */
function computeAmorLinc(
  cost: number,
  datePurchasedValue: CellValue,
  firstPeriodValue: CellValue,
  salvage: number,
  period: number,
  rate: number,
  basis: number,
  ctx: Parameters<FormulaFunctionDefinition["impl"]>[1],
): number | SpreadsheetError {
  if (cost <= 0 || salvage < 0 || rate <= 0 || period < 0) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  if (basis === 2 || !Number.isFinite(basis) || basis < 0 || basis > 4) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  const purchaseSerial = getWholeDateSerialArg(datePurchasedValue, ctx);
  if (isError(purchaseSerial)) return purchaseSerial;
  const firstSerial = getWholeDateSerialArg(firstPeriodValue, ctx);
  if (isError(firstSerial)) return firstSerial;
  if (purchaseSerial > firstSerial) return new SpreadsheetError(ErrorType.NUM);

  const purchaseDate = getUtcDateFromSerial(purchaseSerial);
  const firstPeriodDate = getUtcDateFromSerial(firstSerial);
  const firstFraction = getYearFraction(purchaseDate, firstPeriodDate, basis);

  const annual = cost * rate;
  const firstAmount = annual * firstFraction;
  const target = cost - salvage;
  const periodIndex = Math.floor(period);

  let cumulative = firstAmount;
  if (periodIndex === 0) {
    return Math.min(firstAmount, target);
  }
  for (let p = 1; ; p += 1) {
    if (cumulative >= target) {
      return 0;
    }
    const remaining = target - cumulative;
    const amount = Math.min(annual, remaining);
    if (p === periodIndex) return amount;
    cumulative += amount;
    if (p > 1000) return new SpreadsheetError(ErrorType.NUM);
  }
}

/**
 * AMORDEGRC life-coefficient table per MS docs. Gaps return #NUM!:
 *   (0, 3] ∪ {4} ∪ (4, 5) → undefined.
 * Documented buckets:
 *   life ∈ (3, 4)  → 1.5
 *   life ∈ [5, 6]  → 2
 *   life > 6       → 2.5
 * MS's "between 3 and 4" is strict (open interval) — life == 4 exactly falls
 * into the undefined (4,5] gap that yields #NUM!.
 */
function lifeCoefficient(life: number): number | null {
  if (!Number.isFinite(life) || life <= 0) return null;
  if (life > 3 && life < 4) return 1.5;
  if (life >= 5 && life <= 6) return 2;
  if (life > 6) return 2.5;
  return null;
}
