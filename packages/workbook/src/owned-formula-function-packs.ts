import type {
  FormulaFunctionDefaultValue,
  FormulaFunctionDefinition,
  FormulaFunctionParameter,
  FormulaFunctionSignature,
} from "@msheet/formula/function-definition";
import type { FormulaFunctionLocaleBundle } from "@msheet/formula/function-locale-bundle";
import type { FormulaFunctionPack } from "@msheet/formula/function-pack";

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
      ? { ...descriptor, value: cloneFrozenData(descriptor.value) }
      : {
          configurable: descriptor.configurable,
          enumerable: descriptor.enumerable,
          value: cloneFrozenData(Reflect.get(value, key)),
          writable: true,
        });
  }
  return Object.freeze(clone) as Value;
}

function cloneParameter(parameter: FormulaFunctionParameter): FormulaFunctionParameter {
  return Object.freeze({
    ...parameter,
    ...(parameter.defaultValue !== undefined
      ? { defaultValue: cloneFrozenData(parameter.defaultValue) as FormulaFunctionDefaultValue }
      : {}),
  });
}

function cloneSignature(signature: FormulaFunctionSignature): FormulaFunctionSignature {
  return Object.freeze({
    ...signature,
    parameters: Object.freeze(signature.parameters.map((parameter) => Object.freeze({
      ...parameter,
      ...(parameter.options
        ? { options: Object.freeze(parameter.options.map((option) => Object.freeze({ ...option }))) }
        : {}),
    }))),
  });
}

function cloneDefinition(definition: FormulaFunctionDefinition): FormulaFunctionDefinition {
  return Object.freeze({
    ...definition,
    ...(definition.parameters
      ? { parameters: Object.freeze(definition.parameters.map(cloneParameter)) }
      : {}),
    ...(definition.signature ? { signature: cloneSignature(definition.signature) } : {}),
    // Function closures are trusted, versioned host services. Retaining their
    // identity is intentional so an explicit setter can detect replacement.
    impl: definition.impl,
  });
}

function cloneLocaleBundle(bundle: FormulaFunctionLocaleBundle): FormulaFunctionLocaleBundle {
  return Object.freeze({
    locale: bundle.locale,
    functions: Object.freeze(Object.fromEntries(
      Object.entries(bundle.functions).map(([functionId, entry]) => [
        functionId,
        Object.freeze({
          ...entry,
          ...(entry.parseNames ? { parseNames: Object.freeze([...entry.parseNames]) } : {}),
          ...(entry.parameters
            ? {
                parameters: Object.freeze(Object.fromEntries(
                  Object.entries(entry.parameters).map(([parameterId, parameter]) => [
                    parameterId,
                    typeof parameter === "string" ? parameter : Object.freeze({ ...parameter }),
                  ]),
                )),
              }
            : {}),
        }),
      ]),
    )),
  });
}

/** Own all plain pack metadata while retaining trusted implementation identity. */
export function cloneOwnedFormulaFunctionPacks(
  packs: readonly FormulaFunctionPack[],
): readonly FormulaFunctionPack[] {
  return Object.freeze(packs.map((pack) => Object.freeze({
    ...(pack.name !== undefined ? { name: pack.name } : {}),
    ...(pack.functions
      ? { functions: Object.freeze(pack.functions.map(cloneDefinition)) }
      : {}),
    ...(pack.localeBundles
      ? { localeBundles: Object.freeze(pack.localeBundles.map(cloneLocaleBundle)) }
      : {}),
    ...(pack.signatures
      ? {
          signatures: Object.freeze(Object.fromEntries(
            Object.entries(pack.signatures).map(([functionId, signature]) => [
              functionId,
              cloneSignature(signature),
            ]),
          )),
        }
      : {}),
  })));
}

function semanticDataEqual(left: unknown, right: unknown): boolean {
  if (Object.is(left, right)) return true;
  if (typeof left !== typeof right || left === null || right === null) return false;
  if (typeof left === "function" || typeof right === "function") return false;
  if (typeof left !== "object" || typeof right !== "object") return false;
  if (Array.isArray(left) || Array.isArray(right)) {
    return Array.isArray(left)
      && Array.isArray(right)
      && left.length === right.length
      && left.every((entry, index) => semanticDataEqual(entry, right[index]));
  }
  const leftRecord = left as Record<string, unknown>;
  const rightRecord = right as Record<string, unknown>;
  const leftKeys = Object.keys(leftRecord).filter((key) => leftRecord[key] !== undefined).sort();
  const rightKeys = Object.keys(rightRecord).filter((key) => rightRecord[key] !== undefined).sort();
  return leftKeys.length === rightKeys.length
    && leftKeys.every((key, index) => (
      key === rightKeys[index]
      && semanticDataEqual(leftRecord[key], rightRecord[key])
    ));
}

export function areFormulaFunctionPacksSemanticallyEqual(
  left: readonly FormulaFunctionPack[],
  right: readonly FormulaFunctionPack[],
): boolean {
  return semanticDataEqual(left, right);
}
