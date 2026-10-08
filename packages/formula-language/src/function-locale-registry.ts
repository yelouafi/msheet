import type { FormulaFunctionLocaleEntry } from "@msheet/formula/function-locale-bundle";
import type { SupportedFormulaLocale } from "@msheet/formula/formula-locale";
import {
  resolveFormulaFunctionRegistry,
  type FormulaFunctionResolutionOptions,
} from "./function-registry";

export function resolveFunctionId(
  name: string,
  options: FormulaFunctionResolutionOptions = {},
): string | null {
  return resolveFormulaFunctionRegistry(options).resolveFunctionId(name);
}

export function getFunctionLocaleEntry(
  functionId: string,
  locale: SupportedFormulaLocale = "en",
  options: FormulaFunctionResolutionOptions = {},
): FormulaFunctionLocaleEntry | null {
  return resolveFormulaFunctionRegistry(options).getFunctionLocaleEntry(functionId, locale);
}

export function getFunctionDisplayName(
  functionId: string,
  locale: SupportedFormulaLocale = "en",
  options: FormulaFunctionResolutionOptions = {},
): string | null {
  return resolveFormulaFunctionRegistry(options).getFunctionDisplayName(functionId, locale);
}

export function getFunctionParseNames(
  functionId: string,
  options: FormulaFunctionResolutionOptions = {},
): readonly string[] {
  return resolveFormulaFunctionRegistry(options).getFunctionParseNames(functionId);
}

export function getFunctionLocaleParameterIds(
  functionId: string,
  options: FormulaFunctionResolutionOptions = {},
): readonly string[] {
  return resolveFormulaFunctionRegistry(options).getFunctionLocaleParameterIds(functionId);
}
