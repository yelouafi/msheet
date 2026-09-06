import { createFormulaFunctionRegistry, type FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import type { FormulaFunctionPack } from "@msheet/formula/function-pack";

const READ_METHODS = {
  getFunctionDefinitions: true,
  resolveFunctionDefinition: true,
  getFunctionDefinition: true,
  resolveFunctionId: true,
  getFunctionLocaleEntry: true,
  getFunctionDisplayName: true,
  getFunctionParseNames: true,
  getFunctionLocaleParameterIds: true,
  getLocalizedFunctionName: true,
  getFunctionSearchNames: true,
} satisfies Record<keyof FormulaFunctionRegistryReadView, true>;

/** Capture registry capabilities without exposing its instance or prototype to
 * function implementations. Source closures remain trusted host services. */
export function createFormulaEnvironment(packs: readonly FormulaFunctionPack[]): FormulaFunctionRegistryReadView {
  const registry = createFormulaFunctionRegistry(packs, {includeDefaultPacks: false});
  const view = Object.create(null) as FormulaFunctionRegistryReadView;
  for (const method of Object.keys(READ_METHODS) as (keyof FormulaFunctionRegistryReadView)[]) {
    Object.defineProperty(view, method, {
      value: Object.freeze(registry[method].bind(registry)), enumerable: true,
    });
  }
  return Object.freeze(view);
}
