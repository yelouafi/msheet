import type {
  FormulaFunctionDefinition,
  FormulaFunctionParameter,
  FormulaFunctionSignature,
} from "./function-definition";

function getSynthesizedParameterBaseId(
  parameter: FormulaFunctionParameter,
): string {
  switch (parameter.kind) {
    case "numeric":
    case "approx-number":
    case "strict-approx-number":
    case "count":
    case "truncated":
    case "non-negative-truncated":
      return "number";
    default:
      return "value";
  }
}

export function synthesizeFormulaFunctionParameterIds(
  parameters: readonly FormulaFunctionParameter[],
): string[] {
  const baseIds = parameters.map(getSynthesizedParameterBaseId);
  const counts = new Map<string, number>();
  for (const baseId of baseIds) {
    counts.set(baseId, (counts.get(baseId) ?? 0) + 1);
  }

  const seen = new Map<string, number>();
  return baseIds.map((baseId) => {
    const count = counts.get(baseId) ?? 0;
    if (count <= 1) return baseId;

    const nextCount = (seen.get(baseId) ?? 0) + 1;
    seen.set(baseId, nextCount);
    return `${baseId}${nextCount}`;
  });
}

export function buildFormulaFunctionSignatureFromParameters(
  parameters: readonly FormulaFunctionParameter[],
  parameterIds?: readonly string[],
): FormulaFunctionSignature {
  const synthesizedParameterIds = synthesizeFormulaFunctionParameterIds(parameters);

  return {
    parameters: parameters.map((parameter, index) => ({
      id: parameterIds?.[index] ?? parameter.signatureId ?? synthesizedParameterIds[index] ?? `value${index + 1}`,
      optional: parameter.optional === true || parameter.defaultValue !== undefined,
    })),
  };
}

export function buildFormulaFunctionSignaturesFromDefinitions(
  definitions: readonly FormulaFunctionDefinition[],
): Readonly<Record<string, FormulaFunctionSignature>> {
  return Object.fromEntries(
    definitions.flatMap((definition) => (
      definition.parameters
        ? [[definition.id, buildFormulaFunctionSignatureFromParameters(definition.parameters)]]
        : []
    )),
  );
}
