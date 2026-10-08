import type { FormulaFunctionDefinition } from "@msheet/formula/function-definition";
import type { SupportedFormulaLocale } from "@msheet/formula/formula-locale";
import {
  resolveFormulaFunctionRegistry,
  type FormulaFunctionResolutionOptions,
} from "./function-registry";

export function getFunctionDefinitions(
  options: FormulaFunctionResolutionOptions = {},
): readonly FormulaFunctionDefinition[] {
  return resolveFormulaFunctionRegistry(options).getFunctionDefinitions();
}

export function resolveFunctionDefinition(
  name: string,
  options: FormulaFunctionResolutionOptions = {},
): FormulaFunctionDefinition | undefined {
  return resolveFormulaFunctionRegistry(options).resolveFunctionDefinition(name);
}

export function getFunctionDefinition(
  functionId: string | null | undefined,
  options: FormulaFunctionResolutionOptions = {},
): FormulaFunctionDefinition | undefined {
  return resolveFormulaFunctionRegistry(options).getFunctionDefinition(functionId);
}

export function getLocalizedFunctionName(
  functionId: string,
  locale: SupportedFormulaLocale = "en",
  options: FormulaFunctionResolutionOptions = {},
): string | null {
  return resolveFormulaFunctionRegistry(options).getLocalizedFunctionName(functionId, locale);
}

export function getFunctionSearchNames(
  functionId: string,
  options: FormulaFunctionResolutionOptions = {},
): readonly string[] {
  return resolveFormulaFunctionRegistry(options).getFunctionSearchNames(functionId);
}
