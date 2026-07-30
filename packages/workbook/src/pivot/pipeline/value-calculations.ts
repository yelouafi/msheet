import type { PivotResult } from "../types";
import type { PivotValueCalculationInput } from "./contracts";

/**
 * Applies post-aggregate value calculations.
 *
 * Milestone 3 definitions have no value-calculation configuration, so this
 * stage is intentionally an identity projection. Keeping it explicit gives
 * Show Values As one isolated stage instead of extending base aggregation.
 */
export function applyPivotValueCalculations({
  baseResult,
}: PivotValueCalculationInput): PivotResult {
  return baseResult;
}
