import type {
  FormulaFunctionDefinition,
  FormulaFunctionImplementation,
  FormulaFunctionParameter,
  FormulaFunctionSignature,
  FormulaFunctionSignatureParameter,
} from "./function-definition";
import type {
  FormulaFunctionLocaleBundle,
  FormulaFunctionLocaleEntry,
  FormulaFunctionLocaleParameterEntry,
  FormulaFunctionLocaleParameterMetadata,
} from "./function-locale-bundle";
import type { SupportedFormulaLocale } from "./formula-locale";
import type { FormulaFunctionPack } from "./function-pack";

function normalizeFunctionName(name: string): string {
  return name.trim().toUpperCase();
}

function normalizeParameterMetadata(
  parameter: FormulaFunctionLocaleParameterEntry,
): FormulaFunctionLocaleParameterMetadata {
  return Object.freeze(typeof parameter === "string"
    ? { label: parameter }
    : { ...parameter });
}

function cloneFrozenData<Value>(value: Value): Value {
  if ((typeof value !== "object" && typeof value !== "function") || value === null) {
    return value;
  }
  if (typeof value === "function") return value;
  if (Array.isArray(value)) {
    return Object.freeze(value.map((entry) => cloneFrozenData(entry))) as Value;
  }

  const clone = Object.create(Object.getPrototypeOf(value)) as Record<PropertyKey, unknown>;
  for (const key of Reflect.ownKeys(value)) {
    const descriptor = Object.getOwnPropertyDescriptor(value, key);
    if (!descriptor) continue;
    Object.defineProperty(clone, key, "value" in descriptor
      ? {
          ...descriptor,
          value: cloneFrozenData(descriptor.value),
        }
      : {
          configurable: descriptor.configurable,
          enumerable: descriptor.enumerable,
          value: cloneFrozenData(Reflect.get(value, key)),
          writable: true,
        });
  }
  return Object.freeze(clone) as Value;
}

function cloneFrozenSignatureParameter(
  parameter: FormulaFunctionSignatureParameter,
): FormulaFunctionSignatureParameter {
  return Object.freeze({
    ...parameter,
    ...(parameter.options
      ? {
          options: Object.freeze(parameter.options.map((option) => (
            Object.freeze({ ...option })
          ))),
        }
      : {}),
  });
}

function cloneFrozenSignature(
  signature: FormulaFunctionSignature | undefined,
): FormulaFunctionSignature | undefined {
  return signature
    ? Object.freeze({
        ...signature,
        parameters: Object.freeze(
          signature.parameters.map(cloneFrozenSignatureParameter),
        ),
      })
    : undefined;
}

function cloneFrozenParameter(
  parameter: FormulaFunctionParameter,
): FormulaFunctionParameter {
  return Object.freeze({
    ...parameter,
    ...(parameter.defaultValue !== undefined
      ? { defaultValue: cloneFrozenData(parameter.defaultValue) }
      : {}),
  });
}

function cloneFrozenFunctionDefinition(
  definition: FormulaFunctionDefinition,
  signature: FormulaFunctionSignature | undefined,
): FormulaFunctionDefinition {
  // Implementations are trusted, versioned host services. This wrapper owns
  // the public callable shape and prevents later property replacement on the
  // caller definition from changing the registry. State hidden in the source
  // closure is intentionally outside the plain-data ownership contract.
  const sourceImplementation = definition.impl;
  const {compiledCall,resultCall,referenceCall, ...metadata} = definition;
  const implementation: FormulaFunctionImplementation = (args, ctx, evaluate) => (
    sourceImplementation(args, ctx, evaluate)
  );
  Object.freeze(implementation);

  return Object.freeze({
    ...metadata,
    ...(referenceCall?.implementation === sourceImplementation ? {referenceCall: Object.freeze({...referenceCall})} : {}),
    ...(resultCall?.implementation === sourceImplementation ? {resultCall:Object.freeze({...resultCall})} : {}),
    ...(compiledCall?.implementation === sourceImplementation
      ? {compiledCall: Object.freeze({...compiledCall})} : {}),
    ...(definition.parameters
      ? { parameters: Object.freeze(definition.parameters.map(cloneFrozenParameter)) }
      : {}),
    ...(signature ? { signature: cloneFrozenSignature(signature) } : {}),
    impl: implementation,
  });
}

function cloneFrozenLocaleEntry(
  entry: FormulaFunctionLocaleEntry,
): FormulaFunctionLocaleEntry {
  return Object.freeze({
    ...entry,
    ...(entry.parseNames ? { parseNames: Object.freeze([...entry.parseNames]) } : {}),
    ...(entry.parameters
      ? {
          parameters: Object.freeze(Object.fromEntries(
            Object.entries(entry.parameters).map(([parameterId, parameter]) => [
              parameterId,
              typeof parameter === "string"
                ? parameter
                : normalizeParameterMetadata(parameter),
            ]),
          )),
        }
      : {}),
  });
}

function mergeLocaleEntries(
  baseEntry: FormulaFunctionLocaleEntry | null,
  localizedEntry: FormulaFunctionLocaleEntry | null,
): FormulaFunctionLocaleEntry | null {
  if (!baseEntry && !localizedEntry) return null;

  return Object.freeze({
    displayName: localizedEntry?.displayName ?? baseEntry?.displayName,
    parseNames: Object.freeze([
      ...(localizedEntry?.parseNames ?? baseEntry?.parseNames ?? []),
    ]),
    parameters: Object.freeze({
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
    }),
    description: localizedEntry?.description ?? baseEntry?.description,
  });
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

/** Deeply immutable public view of a shared formula registry. */
export interface FormulaFunctionRegistryReadView {
  readonly getFunctionDefinitions: () => readonly FormulaFunctionDefinition[];
  readonly resolveFunctionDefinition: (
    name: string,
  ) => FormulaFunctionDefinition | undefined;
  readonly getFunctionDefinition: (
    functionId: string | null | undefined,
  ) => FormulaFunctionDefinition | undefined;
  readonly resolveFunctionId: (name: string) => string | null;
  readonly getFunctionLocaleEntry: (
    functionId: string,
    locale?: SupportedFormulaLocale,
  ) => FormulaFunctionLocaleEntry | null;
  readonly getFunctionDisplayName: (
    functionId: string,
    locale?: SupportedFormulaLocale,
  ) => string | null;
  readonly getFunctionParseNames: (functionId: string) => readonly string[];
  readonly getFunctionLocaleParameterIds: (
    functionId: string,
  ) => readonly string[];
  readonly getLocalizedFunctionName: (
    functionId: string,
    locale?: SupportedFormulaLocale,
  ) => string | null;
  readonly getFunctionSearchNames: (functionId: string) => readonly string[];
}

export class FormulaFunctionRegistry implements FormulaFunctionRegistryReadView {
  readonly #functionDefinitions: readonly FormulaFunctionDefinition[];
  readonly #functionsById = new Map<string, FormulaFunctionDefinition>();
  readonly #functionsByCanonicalName = new Map<string, FormulaFunctionDefinition>();
  readonly #functionIdsByName = new Map<string, string>();
  readonly #functionLocaleEntries = new Map<
    string,
    Map<SupportedFormulaLocale, FormulaFunctionLocaleEntry>
  >();

  constructor(
    packs: readonly FormulaFunctionPack[] = [],
  ) {
    const allPacks = [...packs];
    const nextDefinitions: FormulaFunctionDefinition[] = [];

    for (const pack of allPacks) {
      for (const definition of pack.functions ?? []) {
        if (this.#functionsById.has(definition.id)) {
          throw new Error(`Duplicate formula function id "${definition.id}".`);
        }

        const canonicalKey = normalizeFunctionName(definition.canonicalName);
        const existingCanonical = this.#functionsByCanonicalName.get(canonicalKey);
        if (existingCanonical) {
          throw new Error(
            `Duplicate formula function canonical name "${definition.canonicalName}" for "${definition.id}" and "${existingCanonical.id}".`,
          );
        }

        const signature = definition.signature ?? findPackSignature(allPacks, definition.id);
        const registeredDefinition = cloneFrozenFunctionDefinition(
          definition,
          signature,
        );

        nextDefinitions.push(registeredDefinition);
        this.#functionsById.set(registeredDefinition.id, registeredDefinition);
        this.#functionsByCanonicalName.set(canonicalKey, registeredDefinition);
        registerFunctionName(this.#functionIdsByName, registeredDefinition.canonicalName, registeredDefinition.id);
      }
    }

    for (const pack of allPacks) {
      for (const bundle of pack.localeBundles ?? []) {
        this.#registerLocaleBundle(bundle);
      }
    }

    this.#functionDefinitions = Object.freeze(nextDefinitions);
    Object.freeze(this);
  }

  #registerLocaleBundle(bundle: FormulaFunctionLocaleBundle): void {
    for (const [functionId, entry] of Object.entries(bundle.functions)) {
      const localizedEntries = this.#functionLocaleEntries.get(functionId) ?? new Map();
      const registeredEntry = cloneFrozenLocaleEntry(entry);
      localizedEntries.set(bundle.locale, registeredEntry);
      this.#functionLocaleEntries.set(functionId, localizedEntries);

      registerFunctionName(this.#functionIdsByName, registeredEntry.displayName, functionId);
      for (const parseName of registeredEntry.parseNames ?? []) {
        registerFunctionName(this.#functionIdsByName, parseName, functionId);
      }
    }
  }

  getFunctionDefinitions(): readonly FormulaFunctionDefinition[] {
    return this.#functionDefinitions;
  }

  resolveFunctionDefinition(
    name: string,
  ): FormulaFunctionDefinition | undefined {
    const canonicalDefinition = this.#functionsByCanonicalName.get(normalizeFunctionName(name));
    if (canonicalDefinition) return canonicalDefinition;

    const functionId = this.resolveFunctionId(name);
    return functionId ? this.#functionsById.get(functionId) : undefined;
  }

  getFunctionDefinition(
    functionId: string | null | undefined,
  ): FormulaFunctionDefinition | undefined {
    if (!functionId) return undefined;
    return this.#functionsById.get(functionId);
  }

  resolveFunctionId(
    name: string,
  ): string | null {
    return this.#functionIdsByName.get(normalizeFunctionName(name)) ?? null;
  }

  getFunctionLocaleEntry(
    functionId: string,
    locale: SupportedFormulaLocale = "en",
  ): FormulaFunctionLocaleEntry | null {
    const localizedEntries = this.#functionLocaleEntries.get(functionId);
    if (!localizedEntries) return null;
    return mergeLocaleEntries(
      localizedEntries.get("en") ?? null,
      localizedEntries.get(locale) ?? null,
    );
  }

  getFunctionDisplayName(
    functionId: string,
    locale: SupportedFormulaLocale = "en",
  ): string | null {
    return this.getFunctionLocaleEntry(functionId, locale)?.displayName ?? null;
  }

  getFunctionParseNames(
    functionId: string,
  ): readonly string[] {
    const localizedEntries = this.#functionLocaleEntries.get(functionId);
    if (!localizedEntries) return [];

    return Object.freeze(Array.from(new Set(
      [...localizedEntries.values()].flatMap((entry) => (
        entry
          ? [
              ...(entry.displayName ? [entry.displayName] : []),
              ...(entry.parseNames ?? []),
            ]
          : []
      )),
    )));
  }

  getFunctionLocaleParameterIds(
    functionId: string,
  ): readonly string[] {
    const localizedEntries = this.#functionLocaleEntries.get(functionId);
    if (!localizedEntries) return [];

    return Object.freeze(Array.from(new Set(
      [...localizedEntries.values()].flatMap((entry) => (
        entry?.parameters ? Object.keys(entry.parameters) : []
      )),
    )));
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
  ): readonly string[] {
    const definition = this.getFunctionDefinition(functionId);
    if (!definition) return [];

    return Object.freeze(Array.from(new Set([
      definition.canonicalName,
      ...this.getFunctionParseNames(functionId),
    ])));
  }
}

// Registry methods are shared public read operations. Prevent prototype
// replacement from turning an already-published registry into a mutator.
Object.freeze(FormulaFunctionRegistry.prototype);
Object.freeze(FormulaFunctionRegistry);

export function createFormulaFunctionRegistry(
  packs: readonly FormulaFunctionPack[] = [],
): FormulaFunctionRegistry {
  return new FormulaFunctionRegistry(packs);
}
