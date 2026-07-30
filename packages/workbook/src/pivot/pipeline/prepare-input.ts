import { numberBackend } from "@msheet/core/numeric";
import { normalizePivotDefinition } from "../definition";
import type { ComputePivotResultInput } from "../types";
import type { PreparedPivotComputationInput } from "./contracts";
import { validatePivotDefinition } from "./validate-definition";

/**
 * Validates public authoring input and creates the canonical pipeline input.
 */
export function preparePivotComputationInput(
  input: ComputePivotResultInput,
): PreparedPivotComputationInput {
  const numericBackend = input.numericBackend ?? numberBackend;
  validatePivotDefinition(input.fields, input.definition, numericBackend);
  return {
    ...input,
    definition: normalizePivotDefinition(input.definition),
    numericBackend,
  };
}
