import {
  FormulaFunctionRegistry,
  createFormulaFunctionRegistry as createBaseFormulaFunctionRegistry,
} from "@msheet/formula/function-registry";
import type { FormulaFunctionRegistryReadView } from "@msheet/formula/function-registry";
import type { FormulaFunctionPack } from "@msheet/formula/function-pack";

export {
  FormulaFunctionRegistry,
  type FormulaFunctionRegistryReadView,
} from "@msheet/formula/function-registry";

export interface FormulaFunctionRegistryOptions {
  includeDefaultPacks?: boolean;
  /**
   * @deprecated The engine no longer bundles built-in packs. This now controls
   * whether configured default packs are included.
   */
  includeBuiltin?: boolean;
}

export interface FormulaFunctionResolutionOptions {
  functionRegistry?: FormulaFunctionRegistryReadView;
}

export function createFormulaFunctionRegistry(
  packs: readonly FormulaFunctionPack[] = [],
  options: FormulaFunctionRegistryOptions = {},
): FormulaFunctionRegistry {
  const includeDefaultPacks = options.includeDefaultPacks ?? options.includeBuiltin ?? true;
  const allPacks = includeDefaultPacks
    ? [...DEFAULT_FORMULA_FUNCTION_PACKS, ...packs]
    : [...packs];
  return createBaseFormulaFunctionRegistry(allPacks);
}

let DEFAULT_FORMULA_FUNCTION_PACKS: readonly FormulaFunctionPack[] = [];
export let DEFAULT_FORMULA_FUNCTION_REGISTRY: FormulaFunctionRegistry | null = null;

export function setDefaultFormulaFunctionPacks(
  packs: readonly FormulaFunctionPack[],
): void {
  DEFAULT_FORMULA_FUNCTION_PACKS = [...packs];
  DEFAULT_FORMULA_FUNCTION_REGISTRY = null;
}

export function getDefaultFormulaFunctionRegistry(): FormulaFunctionRegistry {
  DEFAULT_FORMULA_FUNCTION_REGISTRY ??= createFormulaFunctionRegistry();
  return DEFAULT_FORMULA_FUNCTION_REGISTRY;
}

export function resolveFormulaFunctionRegistry(
  options: FormulaFunctionResolutionOptions = {},
): FormulaFunctionRegistryReadView {
  return options.functionRegistry ?? getDefaultFormulaFunctionRegistry();
}
