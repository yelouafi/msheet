import { BUILTIN_FORMULA_FUNCTION_LOCALE_BUNDLES } from "./function-locales";
import type {
  FormulaFunctionLocaleBundle,
  FormulaFunctionLocaleEntry,
  FormulaFunctionLocaleParameterEntry,
  FormulaFunctionLocaleParameterMetadata,
} from "./function-locale-bundle";
import type { SupportedFormulaLocale } from "./formula-locale";

const FUNCTION_IDS_BY_NAME = new Map<string, string>();
const REGISTERED_FUNCTION_LOCALE_BUNDLES = new Map<
  SupportedFormulaLocale,
  FormulaFunctionLocaleBundle
>();
const FUNCTION_LOCALE_ENTRIES = new Map<
  string,
  Partial<Record<SupportedFormulaLocale, FormulaFunctionLocaleEntry>>
>();

function normalizeFunctionName(name: string): string {
  return name.trim().toUpperCase();
}

function normalizeParameterMetadata(
  parameter: FormulaFunctionLocaleParameterEntry,
): FormulaFunctionLocaleParameterMetadata {
  return typeof parameter === "string"
    ? { label: parameter }
    : parameter;
}

function mergeLocaleEntries(
  baseEntry: FormulaFunctionLocaleEntry | null,
  localizedEntry: FormulaFunctionLocaleEntry | null,
): FormulaFunctionLocaleEntry | null {
  if (!baseEntry && !localizedEntry) return null;

  return {
    displayName: localizedEntry?.displayName ?? baseEntry?.displayName,
    parseNames: localizedEntry?.parseNames ?? baseEntry?.parseNames,
    parameters: {
      ...Object.fromEntries(
        Object.entries(baseEntry?.parameters ?? {}).map(([parameterId, parameter]) => (
          [parameterId, normalizeParameterMetadata(parameter)]
        )),
      ),
      ...Object.fromEntries(
        Object.entries(localizedEntry?.parameters ?? {}).map(([parameterId, parameter]) => (
          [parameterId, normalizeParameterMetadata(parameter)]
        )),
      ),
    },
    description: localizedEntry?.description ?? baseEntry?.description,
  };
}

function registerFunctionName(name: string | undefined, functionId: string): void {
  if (!name) return;
  const key = normalizeFunctionName(name);
  if (!key) return;

  const existingFunctionId = FUNCTION_IDS_BY_NAME.get(key);
  if (existingFunctionId && existingFunctionId !== functionId) return;
  FUNCTION_IDS_BY_NAME.set(key, functionId);
}

export function registerFunctionLocaleBundle(
  bundle: FormulaFunctionLocaleBundle,
): void {
  REGISTERED_FUNCTION_LOCALE_BUNDLES.set(bundle.locale, bundle);

  FUNCTION_IDS_BY_NAME.clear();
  FUNCTION_LOCALE_ENTRIES.clear();

  for (const registeredBundle of REGISTERED_FUNCTION_LOCALE_BUNDLES.values()) {
    for (const [functionId, entry] of Object.entries(registeredBundle.functions)) {
      const localizedEntries = FUNCTION_LOCALE_ENTRIES.get(functionId) ?? {};
      localizedEntries[registeredBundle.locale] = entry;
      FUNCTION_LOCALE_ENTRIES.set(functionId, localizedEntries);

      registerFunctionName(entry.displayName, functionId);
      for (const parseName of entry.parseNames ?? []) {
        registerFunctionName(parseName, functionId);
      }
    }
  }
}

export function resolveFunctionId(
  name: string,
): string | null {
  return FUNCTION_IDS_BY_NAME.get(normalizeFunctionName(name)) ?? null;
}

export function getFunctionLocaleEntry(
  functionId: string,
  locale: SupportedFormulaLocale = "en",
): FormulaFunctionLocaleEntry | null {
  const localizedEntries = FUNCTION_LOCALE_ENTRIES.get(functionId);
  if (!localizedEntries) return null;
  return mergeLocaleEntries(localizedEntries.en ?? null, localizedEntries[locale] ?? null);
}

export function getFunctionDisplayName(
  functionId: string,
  locale: SupportedFormulaLocale = "en",
): string | null {
  return getFunctionLocaleEntry(functionId, locale)?.displayName ?? null;
}

export function getFunctionParseNames(
  functionId: string,
): string[] {
  const localizedEntries = FUNCTION_LOCALE_ENTRIES.get(functionId);
  if (!localizedEntries) return [];

  return Array.from(new Set(
    Object.values(localizedEntries).flatMap((entry) => (
      entry
        ? [
            ...(entry.displayName ? [entry.displayName] : []),
            ...(entry.parseNames ?? []),
          ]
        : []
    )),
  ));
}

export function getFunctionLocaleParameterIds(
  functionId: string,
): string[] {
  const localizedEntries = FUNCTION_LOCALE_ENTRIES.get(functionId);
  if (!localizedEntries) return [];

  return Array.from(new Set(
    Object.values(localizedEntries).flatMap((entry) => (
      entry?.parameters ? Object.keys(entry.parameters) : []
    )),
  ));
}

for (const bundle of BUILTIN_FORMULA_FUNCTION_LOCALE_BUNDLES) {
  registerFunctionLocaleBundle(bundle);
}
