import type { NumericBackend } from "@msheet/core/numeric";
import type {
  ComputePivotResultInput,
  NormalizedPivotDefinition,
  PivotResult,
} from "../types";
import type { PivotSourceMember } from "../report";

declare const pivotBaseAggregationResultBrand: unique symbol;

/**
 * Semantic aggregate output before post-aggregate value calculations.
 *
 * It currently has the same runtime representation as `PivotResult`, but the
 * brand prevents later value-calculation work from being folded back into the
 * base aggregation stage accidentally.
 */
export type PivotBaseAggregationResult = PivotResult & {
  readonly [pivotBaseAggregationResultBrand]: true;
};

export type PreparedPivotComputationInput =
  Omit<ComputePivotResultInput, "definition" | "numericBackend"> & {
    definition: NormalizedPivotDefinition;
    numericBackend: NumericBackend;
    sourceMembers: readonly PivotSourceMember[];
  };

export interface PivotValueCalculationInput {
  baseResult: PivotBaseAggregationResult;
  definition: NormalizedPivotDefinition;
  numericBackend: NumericBackend;
}
