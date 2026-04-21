import type { CellValue } from "../../core/types";
import type {
  FormulaFunctionDefinition,
  FormulaFunctionParameter,
} from "../function-definition";
import { SpreadsheetError, ErrorType, isError } from "../../core/errors";
import { coerceScalarToNumeric, isTruthyValue } from "../coercion";
import {
  createLiftedArrayValue,
  resolveArrayLiftShape,
} from "../array-lifting";
import { isArrayLikeValue, type FormulaResult } from "../reference-value";
import {
  createVectorizedFunctionImplementation,
  type VectorizedFormulaFunctionArgument,
} from "../function-runner";

type FinancialEvalContext = Parameters<FormulaFunctionDefinition["impl"]>[1];
type FinancialDepreciationFunctionBase = Omit<FormulaFunctionDefinition, "impl" | "parameters">;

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
      const cost = evaluate(args[0], ctx);
      const salvage = evaluate(args[1], ctx);
      const life = evaluate(args[2], ctx);
      const startPeriod = evaluate(args[3], ctx);
      const endPeriod = evaluate(args[4], ctx);
      const factor = args.length >= 6 ? evaluate(args[5], ctx) : ctx.numeric.fromNumber(2);

      let noSwitchValue = false;
      if (args.length >= 7) {
        const noSwitchArg = evaluate(args[6], ctx);
        // `no_switch` is a scalar boolean flag; collapse arrays by taking the
        // top-left cell's truthiness (matches Excel's general scalar-coercion
        // fallback for non-array args).
        if (isError(noSwitchArg)) return noSwitchArg;
        noSwitchValue = isTruthyValue(noSwitchArg, ctx.numeric);
      }

      const computeScalar = (
        costValue: number,
        salvageValue: number,
        lifeValue: number,
        startValue: number,
        endValue: number,
        factorValue: number,
      ): CellValue => {
        const result = computeVdb(
          costValue,
          salvageValue,
          lifeValue,
          startValue,
          endValue,
          factorValue,
          noSwitchValue,
        );
        if (typeof result !== "number") return result;
        return toFiniteNumericResult(result, ctx);
      };

      // Lift over the six numeric arguments; `no_switch` has already been
      // resolved to a scalar boolean.
      return liftSenaryApproxArgs(
        cost,
        salvage,
        life,
        startPeriod,
        endPeriod,
        factor,
        ctx,
        computeScalar,
      );
    },
  },
];

/**
 * Lift a six-argument numeric computation over array-shaped arguments,
 * matching the pattern used by the financial TVM follow-ons module.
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
