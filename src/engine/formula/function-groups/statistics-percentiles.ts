import type { ASTNode } from "../ast";
import type { FormulaFunctionDefinition } from "../function-definition";
import { SpreadsheetError, ErrorType, isError } from "../../core/errors";
import { coerceToNumeric } from "../coercion";
import type { EvalContext } from "../evaluator";
import { collectNumbers } from "./shared";
import { type FormulaResult } from "../reference-value";

// ---------------------------------------------------------------------------
// Helpers
// ---------------------------------------------------------------------------

/**
 * Collect numbers from args, convert to plain JS numbers, and sort ascending.
 */
function collectSortedNumbers(
  args: ASTNode[],
  ctx: EvalContext,
  evaluate: (node: ASTNode, ctx: EvalContext) => FormulaResult,
): number[] | SpreadsheetError {
  const nums = collectNumbers(args, ctx, evaluate);
  if (isError(nums)) return nums;
  const plain = nums.map((n) => ctx.numeric.toApproxNumber(n));
  plain.sort((a, b) => a - b);
  return plain;
}

/**
 * PERCENTILE.INC core: linear interpolation, k in [0, 1] inclusive.
 * Assumes sorted is already sorted ascending and non-empty.
 */
function percentileInc(sorted: number[], k: number): number {
  const n = sorted.length;
  const index = k * (n - 1);
  const lo = Math.floor(index);
  const hi = Math.ceil(index);
  if (lo === hi) return sorted[lo];
  return sorted[lo] + (index - lo) * (sorted[hi] - sorted[lo]);
}

/**
 * PERCENTILE.EXC core: exclusive interpolation, k in (0, 1).
 * Also validates that k > 1/(n+1) and k < n/(n+1).
 * Returns SpreadsheetError on invalid k.
 */
function percentileExc(sorted: number[], k: number): number | SpreadsheetError {
  const n = sorted.length;
  if (k <= 0 || k >= 1) return new SpreadsheetError(ErrorType.NUM);
  if (k <= 1 / (n + 1) || k >= n / (n + 1)) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  const index = k * (n + 1) - 1;
  const lo = Math.floor(index);
  const hi = Math.ceil(index);
  if (lo === hi) return sorted[lo];
  return sorted[lo] + (index - lo) * (sorted[hi] - sorted[lo]);
}

// ---------------------------------------------------------------------------
// PERCENTILE.INC  (canonical) — alias: PERCENTILE
// ---------------------------------------------------------------------------
const PERCENTILE_INC: FormulaFunctionDefinition = {
  id: "PERCENTILE.INC",
  canonicalName: "PERCENTILE.INC",
  category: "statistical",
  aliases: ["PERCENTILE"],
  impl(args, ctx, evaluate) {
    if (args.length < 2) return new SpreadsheetError(ErrorType.VALUE);

    const sorted = collectSortedNumbers([args[0]], ctx, evaluate);
    if (isError(sorted)) return sorted;
    if (sorted.length === 0) return new SpreadsheetError(ErrorType.NUM);

    const kVal = evaluate(args[1], ctx);
    if (isError(kVal)) return kVal;
    const kNumeric = coerceToNumeric(kVal, ctx.numeric);
    if (isError(kNumeric)) return kNumeric;
    const k = ctx.numeric.toApproxNumber(kNumeric);

    if (k < 0 || k > 1) return new SpreadsheetError(ErrorType.NUM);

    return ctx.numeric.fromNumber(percentileInc(sorted, k));
  },
};

// ---------------------------------------------------------------------------
// PERCENTILE.EXC
// ---------------------------------------------------------------------------
const PERCENTILE_EXC: FormulaFunctionDefinition = {
  id: "PERCENTILE.EXC",
  canonicalName: "PERCENTILE.EXC",
  category: "statistical",
  impl(args, ctx, evaluate) {
    if (args.length < 2) return new SpreadsheetError(ErrorType.VALUE);

    const sorted = collectSortedNumbers([args[0]], ctx, evaluate);
    if (isError(sorted)) return sorted;
    if (sorted.length === 0) return new SpreadsheetError(ErrorType.NUM);

    const kVal = evaluate(args[1], ctx);
    if (isError(kVal)) return kVal;
    const kNumeric = coerceToNumeric(kVal, ctx.numeric);
    if (isError(kNumeric)) return kNumeric;
    const k = ctx.numeric.toApproxNumber(kNumeric);

    const result = percentileExc(sorted, k);
    if (isError(result)) return result;
    return ctx.numeric.fromNumber(result);
  },
};

// ---------------------------------------------------------------------------
// PERCENTRANK.INC  (canonical) — alias: PERCENTRANK
// Inverse of PERCENTILE.INC: rank = position / (n-1)
// ---------------------------------------------------------------------------
const PERCENTRANK_INC: FormulaFunctionDefinition = {
  id: "PERCENTRANK.INC",
  canonicalName: "PERCENTRANK.INC",
  category: "statistical",
  aliases: ["PERCENTRANK"],
  impl(args, ctx, evaluate) {
    if (args.length < 2) return new SpreadsheetError(ErrorType.VALUE);

    const sorted = collectSortedNumbers([args[0]], ctx, evaluate);
    if (isError(sorted)) return sorted;
    if (sorted.length === 0) return new SpreadsheetError(ErrorType.NUM);

    const xVal = evaluate(args[1], ctx);
    if (isError(xVal)) return xVal;
    const xNumeric = coerceToNumeric(xVal, ctx.numeric);
    if (isError(xNumeric)) return xNumeric;
    const x = ctx.numeric.toApproxNumber(xNumeric);

    const n = sorted.length;
    const min = sorted[0];
    const max = sorted[n - 1];

    if (x < min || x > max) return new SpreadsheetError(ErrorType.NA);

    // Find surrounding indices
    let lo = 0;
    for (let i = 0; i < n - 1; i++) {
      if (sorted[i] <= x && x <= sorted[i + 1]) {
        lo = i;
        break;
      }
    }

    // Check for exact match at the end
    if (x === max) {
      return ctx.numeric.fromNumber(1);
    }

    let rank: number;
    if (sorted[lo] === x) {
      rank = lo / (n - 1);
    } else {
      const frac = (x - sorted[lo]) / (sorted[lo + 1] - sorted[lo]);
      rank = (lo + frac) / (n - 1);
    }

    return ctx.numeric.fromNumber(rank);
  },
};

// ---------------------------------------------------------------------------
// PERCENTRANK.EXC
// rank = (position + 1) / (n + 1)
// ---------------------------------------------------------------------------
const PERCENTRANK_EXC: FormulaFunctionDefinition = {
  id: "PERCENTRANK.EXC",
  canonicalName: "PERCENTRANK.EXC",
  category: "statistical",
  impl(args, ctx, evaluate) {
    if (args.length < 2) return new SpreadsheetError(ErrorType.VALUE);

    const sorted = collectSortedNumbers([args[0]], ctx, evaluate);
    if (isError(sorted)) return sorted;
    if (sorted.length === 0) return new SpreadsheetError(ErrorType.NUM);

    const xVal = evaluate(args[1], ctx);
    if (isError(xVal)) return xVal;
    const xNumeric = coerceToNumeric(xVal, ctx.numeric);
    if (isError(xNumeric)) return xNumeric;
    const x = ctx.numeric.toApproxNumber(xNumeric);

    const n = sorted.length;
    const min = sorted[0];
    const max = sorted[n - 1];

    if (x < min || x > max) return new SpreadsheetError(ErrorType.NA);

    // Find surrounding indices
    let lo = 0;
    for (let i = 0; i < n - 1; i++) {
      if (sorted[i] <= x && x <= sorted[i + 1]) {
        lo = i;
        break;
      }
    }

    let rank: number;
    if (sorted[lo] === x) {
      rank = (lo + 1) / (n + 1);
    } else {
      const frac = (x - sorted[lo]) / (sorted[lo + 1] - sorted[lo]);
      rank = (lo + 1 + frac) / (n + 1);
    }

    return ctx.numeric.fromNumber(rank);
  },
};

// ---------------------------------------------------------------------------
// QUARTILE.INC  (canonical) — alias: QUARTILE
// Delegates to PERCENTILE.INC with k = quart/4, quart in {0,1,2,3,4}
// ---------------------------------------------------------------------------
const QUARTILE_INC: FormulaFunctionDefinition = {
  id: "QUARTILE.INC",
  canonicalName: "QUARTILE.INC",
  category: "statistical",
  aliases: ["QUARTILE"],
  impl(args, ctx, evaluate) {
    if (args.length < 2) return new SpreadsheetError(ErrorType.VALUE);

    const sorted = collectSortedNumbers([args[0]], ctx, evaluate);
    if (isError(sorted)) return sorted;
    if (sorted.length === 0) return new SpreadsheetError(ErrorType.NUM);

    const qVal = evaluate(args[1], ctx);
    if (isError(qVal)) return qVal;
    const qNumeric = coerceToNumeric(qVal, ctx.numeric);
    if (isError(qNumeric)) return qNumeric;
    const quart = Math.trunc(ctx.numeric.toApproxNumber(qNumeric));

    if (quart < 0 || quart > 4) return new SpreadsheetError(ErrorType.NUM);

    const k = quart / 4;
    return ctx.numeric.fromNumber(percentileInc(sorted, k));
  },
};

// ---------------------------------------------------------------------------
// QUARTILE.EXC
// Delegates to PERCENTILE.EXC with k = quart/4, quart in {1,2,3}
// ---------------------------------------------------------------------------
const QUARTILE_EXC: FormulaFunctionDefinition = {
  id: "QUARTILE.EXC",
  canonicalName: "QUARTILE.EXC",
  category: "statistical",
  impl(args, ctx, evaluate) {
    if (args.length < 2) return new SpreadsheetError(ErrorType.VALUE);

    const sorted = collectSortedNumbers([args[0]], ctx, evaluate);
    if (isError(sorted)) return sorted;
    if (sorted.length === 0) return new SpreadsheetError(ErrorType.NUM);

    const qVal = evaluate(args[1], ctx);
    if (isError(qVal)) return qVal;
    const qNumeric = coerceToNumeric(qVal, ctx.numeric);
    if (isError(qNumeric)) return qNumeric;
    const quart = Math.trunc(ctx.numeric.toApproxNumber(qNumeric));

    if (quart < 1 || quart > 3) return new SpreadsheetError(ErrorType.NUM);

    const k = quart / 4;
    const result = percentileExc(sorted, k);
    if (isError(result)) return result;
    return ctx.numeric.fromNumber(result);
  },
};

// ---------------------------------------------------------------------------
// Export
// ---------------------------------------------------------------------------
export const STATISTICS_PERCENTILES_FUNCTIONS: FormulaFunctionDefinition[] = [
  PERCENTILE_INC,
  PERCENTILE_EXC,
  PERCENTRANK_INC,
  PERCENTRANK_EXC,
  QUARTILE_INC,
  QUARTILE_EXC,
];
