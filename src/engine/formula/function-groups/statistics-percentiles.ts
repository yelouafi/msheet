import type { ASTNode } from "../ast";
import type { CellValue } from "../../core/types";
import type {
  FormulaFunctionDefinition,
  FormulaFunctionParameter,
} from "../function-definition";
import { SpreadsheetError, ErrorType, isError } from "../../core/errors";
import type { EvalContext } from "../evaluator";
import {
  createVectorizedFunctionImplementation,
  type VectorizedFormulaFunctionArgument,
} from "../function-runner";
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

type StatisticsPercentilesEvalContext = Parameters<FormulaFunctionDefinition["impl"]>[1];
type StatisticsPercentileFunctionBase = Omit<FormulaFunctionDefinition, "impl" | "parameters">;

function defineSortedStatisticVectorizedFunction(
  definition: StatisticsPercentileFunctionBase & {
    parameter?: FormulaFunctionParameter;
  },
  implementation: (
    sorted: readonly number[],
    value: VectorizedFormulaFunctionArgument,
    ctx: StatisticsPercentilesEvalContext,
  ) => CellValue,
): FormulaFunctionDefinition {
  const { parameter = { kind: "approx-number" }, ...baseDefinition } = definition;

  return {
    ...baseDefinition,
    parameters: [parameter],
    impl(args, ctx, evaluate) {
      if (args.length < 2) return new SpreadsheetError(ErrorType.VALUE);

      const sorted = collectSortedNumbers([args[0]], ctx, evaluate);
      if (isError(sorted)) return sorted;
      if (sorted.length === 0) return new SpreadsheetError(ErrorType.NUM);

      const vectorizedImpl = createVectorizedFunctionImplementation({
        parameters: [parameter],
        implementation: ([value], innerCtx) => implementation(
          sorted,
          value,
          innerCtx as StatisticsPercentilesEvalContext,
        ),
      });

      return vectorizedImpl([args[1]], ctx, evaluate);
    },
  };
}

// ---------------------------------------------------------------------------
// PERCENTILE.INC  (canonical) — alias: PERCENTILE
// ---------------------------------------------------------------------------
const PERCENTILE_INC = defineSortedStatisticVectorizedFunction(
  {
    id: "PERCENTILE.INC",
    canonicalName: "PERCENTILE.INC",
    category: "statistical",
    aliases: ["PERCENTILE"],
  },
  (sorted, k, ctx) => {
    const approxK = k as number;
    if (approxK < 0 || approxK > 1) return new SpreadsheetError(ErrorType.NUM);
    return ctx.numeric.fromNumber(percentileInc([...sorted], approxK));
  },
);

// ---------------------------------------------------------------------------
// PERCENTILE.EXC
// ---------------------------------------------------------------------------
const PERCENTILE_EXC = defineSortedStatisticVectorizedFunction(
  {
    id: "PERCENTILE.EXC",
    canonicalName: "PERCENTILE.EXC",
    category: "statistical",
  },
  (sorted, k, ctx) => {
    const result = percentileExc([...sorted], k as number);
    if (isError(result)) return result;
    return ctx.numeric.fromNumber(result);
  },
);

// ---------------------------------------------------------------------------
// PERCENTRANK.INC  (canonical) — alias: PERCENTRANK
// Inverse of PERCENTILE.INC: rank = position / (n-1)
// ---------------------------------------------------------------------------
const PERCENTRANK_INC = defineSortedStatisticVectorizedFunction(
  {
    id: "PERCENTRANK.INC",
    canonicalName: "PERCENTRANK.INC",
    category: "statistical",
    aliases: ["PERCENTRANK"],
  },
  (sorted, x, ctx) => {
    const value = x as number;
    const n = sorted.length;
    const min = sorted[0]!;
    const max = sorted[n - 1]!;
    if (value < min || value > max) return new SpreadsheetError(ErrorType.NA);

    let lo = 0;
    for (let i = 0; i < n - 1; i += 1) {
      if (sorted[i]! <= value && value <= sorted[i + 1]!) {
        lo = i;
        break;
      }
    }

    if (value === max) {
      return ctx.numeric.fromNumber(1);
    }

    const rank = sorted[lo] === value
      ? lo / (n - 1)
      : (lo + ((value - sorted[lo]!) / (sorted[lo + 1]! - sorted[lo]!))) / (n - 1);

    return ctx.numeric.fromNumber(rank);
  },
);

// ---------------------------------------------------------------------------
// PERCENTRANK.EXC
// rank = (position + 1) / (n + 1)
// ---------------------------------------------------------------------------
const PERCENTRANK_EXC = defineSortedStatisticVectorizedFunction(
  {
    id: "PERCENTRANK.EXC",
    canonicalName: "PERCENTRANK.EXC",
    category: "statistical",
  },
  (sorted, x, ctx) => {
    const value = x as number;
    const n = sorted.length;
    const min = sorted[0]!;
    const max = sorted[n - 1]!;
    if (value < min || value > max) return new SpreadsheetError(ErrorType.NA);

    let lo = 0;
    for (let i = 0; i < n - 1; i += 1) {
      if (sorted[i]! <= value && value <= sorted[i + 1]!) {
        lo = i;
        break;
      }
    }

    const rank = sorted[lo] === value
      ? (lo + 1) / (n + 1)
      : (lo + 1 + ((value - sorted[lo]!) / (sorted[lo + 1]! - sorted[lo]!))) / (n + 1);

    return ctx.numeric.fromNumber(rank);
  },
);

// ---------------------------------------------------------------------------
// QUARTILE.INC  (canonical) — alias: QUARTILE
// Delegates to PERCENTILE.INC with k = quart/4, quart in {0,1,2,3,4}
// ---------------------------------------------------------------------------
const QUARTILE_INC = defineSortedStatisticVectorizedFunction(
  {
    id: "QUARTILE.INC",
    canonicalName: "QUARTILE.INC",
    category: "statistical",
    aliases: ["QUARTILE"],
    parameter: { kind: "count" },
  },
  (sorted, quart, ctx) => {
    const quartValue = quart as number;
    if (quartValue < 0 || quartValue > 4) return new SpreadsheetError(ErrorType.NUM);
    return ctx.numeric.fromNumber(percentileInc([...sorted], quartValue / 4));
  },
);

// ---------------------------------------------------------------------------
// QUARTILE.EXC
// Delegates to PERCENTILE.EXC with k = quart/4, quart in {1,2,3}
// ---------------------------------------------------------------------------
const QUARTILE_EXC = defineSortedStatisticVectorizedFunction(
  {
    id: "QUARTILE.EXC",
    canonicalName: "QUARTILE.EXC",
    category: "statistical",
    parameter: { kind: "count" },
  },
  (sorted, quart, ctx) => {
    const quartValue = quart as number;
    if (quartValue < 1 || quartValue > 3) return new SpreadsheetError(ErrorType.NUM);
    const result = percentileExc([...sorted], quartValue / 4);
    if (isError(result)) return result;
    return ctx.numeric.fromNumber(result);
  },
);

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
