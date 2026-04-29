import {
  FormulaFunctionRegistry,
  createFormulaFunctionRegistry as createBaseFormulaFunctionRegistry,
} from "@msheet/formula/function-registry";
import { BUILTIN_FORMULA_FUNCTION_PACKS } from "./builtin-function-pack";
import type { FormulaFunctionPack } from "./function-pack";

export { FormulaFunctionRegistry } from "@msheet/formula/function-registry";

export interface FormulaFunctionRegistryOptions {
  includeBuiltin?: boolean;
}

export interface FormulaFunctionResolutionOptions {
  functionRegistry?: FormulaFunctionRegistry;
}

export function createFormulaFunctionRegistry(
  packs: readonly FormulaFunctionPack[] = [],
  options: FormulaFunctionRegistryOptions = {},
): FormulaFunctionRegistry {
  const allPacks = options.includeBuiltin === false
    ? [...packs]
    : [...BUILTIN_FORMULA_FUNCTION_PACKS, ...packs];
  return createBaseFormulaFunctionRegistry(allPacks);
}

export let DEFAULT_FORMULA_FUNCTION_REGISTRY: FormulaFunctionRegistry | null = null;

export function getDefaultFormulaFunctionRegistry(): FormulaFunctionRegistry {
  DEFAULT_FORMULA_FUNCTION_REGISTRY ??= createFormulaFunctionRegistry();
  return DEFAULT_FORMULA_FUNCTION_REGISTRY;
}

export function resolveFormulaFunctionRegistry(
  options: FormulaFunctionResolutionOptions = {},
): FormulaFunctionRegistry {
  return options.functionRegistry ?? getDefaultFormulaFunctionRegistry();
}
