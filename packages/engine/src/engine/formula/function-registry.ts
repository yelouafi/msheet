import { BUILTIN_FORMULA_FUNCTION_PACKS } from "./builtin-function-pack";
import type {
  FormulaFunctionDefinition,
  FormulaFunctionSignature,
} from "./function-definition";
import type {
  FormulaFunctionLocaleBundle,
  FormulaFunctionLocaleEntry,
  FormulaFunctionLocaleParameterEntry,
  FormulaFunctionLocaleParameterMetadata,
} from "./function-locale-bundle";
import type { SupportedFormulaLocale } from "./formula-locale";
import type { FormulaFunctionPack } from "./function-pack";

export interface FormulaFunctionRegistryOptions {
  includeBuiltin?: boolean;
}

export interface FormulaFunctionResolutionOptions {
  functionRegistry?: FormulaFunctionRegistry;
}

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

function registerFunctionName(
  functionIdsByName: Map<string, string>,
  name: string | undefined,
  functionId: string,
): void {
  if (!name) return;
  const key = normalizeFunctionName(name);
  if (!key) return;

  const existingFunctionId = functionIdsByName.get(key);
  if (existingFunctionId && existingFunctionId !== functionId) return;
  functionIdsByName.set(key, functionId);
}

function findPackSignature(
  packs: readonly FormulaFunctionPack[],
  functionId: string,
): FormulaFunctionSignature | undefined {
  for (let index = packs.length - 1; index >= 0; index -= 1) {
    const signature = packs[index]?.signatures?.[functionId];
    if (signature) return signature;
  }
  return undefined;
}

export class FormulaFunctionRegistry {
  private readonly functionDefinitions: readonly FormulaFunctionDefinition[];
  private readonly functionsById = new Map<string, FormulaFunctionDefinition>();
  private readonly functionsByCanonicalName = new Map<string, FormulaFunctionDefinition>();
  private readonly functionIdsByName = new Map<string, string>();
  private readonly functionLocaleEntries = new Map<
    string,
    Partial<Record<SupportedFormulaLocale, FormulaFunctionLocaleEntry>>
  >();

  constructor(
    packs: readonly FormulaFunctionPack[] = [],
    options: FormulaFunctionRegistryOptions = {},
  ) {
    const allPacks = options.includeBuiltin === false
      ? [...packs]
      : [...BUILTIN_FORMULA_FUNCTION_PACKS, ...packs];
    const nextDefinitions: FormulaFunctionDefinition[] = [];

    for (const pack of allPacks) {
      for (const definition of pack.functions ?? []) {
        if (this.functionsById.has(definition.id)) {
          throw new Error(`Duplicate formula function id "${definition.id}".`);
        }

        const canonicalKey = normalizeFunctionName(definition.canonicalName);
        const existingCanonical = this.functionsByCanonicalName.get(canonicalKey);
        if (existingCanonical) {
          throw new Error(
            `Duplicate formula function canonical name "${definition.canonicalName}" for "${definition.id}" and "${existingCanonical.id}".`,
          );
        }

        const signature = definition.signature ?? findPackSignature(allPacks, definition.id);
        const registeredDefinition = signature
          ? { ...definition, signature }
          : definition;

        nextDefinitions.push(registeredDefinition);
        this.functionsById.set(registeredDefinition.id, registeredDefinition);
        this.functionsByCanonicalName.set(canonicalKey, registeredDefinition);
        registerFunctionName(this.functionIdsByName, registeredDefinition.canonicalName, registeredDefinition.id);
      }
    }

    for (const pack of allPacks) {
      for (const bundle of pack.localeBundles ?? []) {
        this.registerLocaleBundle(bundle);
      }
    }

    this.functionDefinitions = nextDefinitions;
  }

  private registerLocaleBundle(bundle: FormulaFunctionLocaleBundle): void {
    for (const [functionId, entry] of Object.entries(bundle.functions)) {
      const localizedEntries = this.functionLocaleEntries.get(functionId) ?? {};
      localizedEntries[bundle.locale] = entry;
      this.functionLocaleEntries.set(functionId, localizedEntries);

      registerFunctionName(this.functionIdsByName, entry.displayName, functionId);
      for (const parseName of entry.parseNames ?? []) {
        registerFunctionName(this.functionIdsByName, parseName, functionId);
      }
    }
  }

  getFunctionDefinitions(): readonly FormulaFunctionDefinition[] {
    return this.functionDefinitions;
  }

  resolveFunctionDefinition(
    name: string,
  ): FormulaFunctionDefinition | undefined {
    const canonicalDefinition = this.functionsByCanonicalName.get(normalizeFunctionName(name));
    if (canonicalDefinition) return canonicalDefinition;

    const functionId = this.resolveFunctionId(name);
    return functionId ? this.functionsById.get(functionId) : undefined;
  }

  getFunctionDefinition(
    functionId: string | null | undefined,
  ): FormulaFunctionDefinition | undefined {
    if (!functionId) return undefined;
    return this.functionsById.get(functionId);
  }

  resolveFunctionId(
    name: string,
  ): string | null {
    return this.functionIdsByName.get(normalizeFunctionName(name)) ?? null;
  }

  getFunctionLocaleEntry(
    functionId: string,
    locale: SupportedFormulaLocale = "en",
  ): FormulaFunctionLocaleEntry | null {
    const localizedEntries = this.functionLocaleEntries.get(functionId);
    if (!localizedEntries) return null;
    return mergeLocaleEntries(localizedEntries.en ?? null, localizedEntries[locale] ?? null);
  }

  getFunctionDisplayName(
    functionId: string,
    locale: SupportedFormulaLocale = "en",
  ): string | null {
    return this.getFunctionLocaleEntry(functionId, locale)?.displayName ?? null;
  }

  getFunctionParseNames(
    functionId: string,
  ): string[] {
    const localizedEntries = this.functionLocaleEntries.get(functionId);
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

  getFunctionLocaleParameterIds(
    functionId: string,
  ): string[] {
    const localizedEntries = this.functionLocaleEntries.get(functionId);
    if (!localizedEntries) return [];

    return Array.from(new Set(
      Object.values(localizedEntries).flatMap((entry) => (
        entry?.parameters ? Object.keys(entry.parameters) : []
      )),
    ));
  }

  getLocalizedFunctionName(
    functionId: string,
    locale: SupportedFormulaLocale = "en",
  ): string | null {
    const definition = this.getFunctionDefinition(functionId);
    if (!definition) return null;
    return this.getFunctionDisplayName(functionId, locale) ?? definition.canonicalName;
  }

  getFunctionSearchNames(
    functionId: string,
  ): string[] {
    const definition = this.getFunctionDefinition(functionId);
    if (!definition) return [];

    return Array.from(new Set([
      definition.canonicalName,
      ...this.getFunctionParseNames(functionId),
    ]));
  }
}

export function createFormulaFunctionRegistry(
  packs: readonly FormulaFunctionPack[] = [],
  options: FormulaFunctionRegistryOptions = {},
): FormulaFunctionRegistry {
  return new FormulaFunctionRegistry(packs, options);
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
