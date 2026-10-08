import {createOwnedNumericBackend, numberBackend, type NumericBackend} from "@msheet/core/numeric";
import { createFormulaFunctionRegistry, type FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import type { FormulaFunctionPack } from "@msheet/formula/function-pack";
import { equalData } from "./internal/equal-data";

// Host services follow the captured environment without entering workbook data.
// Standalone feature environments retain the stable default; runtime factories
// explicitly capture even that default to provide per-instance ownership.
const numericBackends = new WeakMap<FormulaFunctionRegistryReadView, NumericBackend>();

export function readEnvironmentNumeric(registry?: FormulaFunctionRegistryReadView): NumericBackend {
  return (registry && numericBackends.get(registry)) ?? numberBackend;
}

/** Rebind captured formula capabilities without reading host metadata again. */
export function bindFormulaEnvironmentNumeric(registry: FormulaFunctionRegistryReadView, numeric: NumericBackend): FormulaFunctionRegistryReadView {
  if (numericBackends.get(registry) === numeric) return registry;
  const view = Object.freeze(Object.assign(Object.create(null), registry)) as FormulaFunctionRegistryReadView;
  const packs = capturedPacks.get(registry);
  if (!packs) throw new TypeError("Expected a captured formula environment.");
  capturedPacks.set(view, packs);
  numericBackends.set(view, numeric);
  return view;
}

const capturedPacks = new WeakMap<FormulaFunctionRegistryReadView, readonly FormulaFunctionPack[]>();

/** Host extension metadata can include callable defaults and spreadsheet-error
 * instances. Capture their data before registry construction, retaining trusted
 * function identity so equivalent reinstallations can be recognized. */
function capturePackData<T>(input: T, active = new Set<object>()): T {
  if (!input || typeof input !== "object") return input;
  if (active.has(input)) throw new TypeError("Formula pack metadata must be acyclic.");
  active.add(input);
  const copy = Array.isArray(input) ? new Array(input.length) : Object.create(Object.getPrototypeOf(input));
  for (const key of Reflect.ownKeys(input)) {
    if (Array.isArray(input) && key === "length") continue;
    const descriptor = Object.getOwnPropertyDescriptor(input, key)!;
    const value = Reflect.get(input, key);
    // Optional undefined fields have the same meaning as omitted fields.
    if (value !== undefined) Object.defineProperty(copy, key, {
      value: capturePackData(value, active), enumerable: descriptor.enumerable,
    });
  }
  active.delete(input);
  return Object.freeze(copy) as T;
}

export function sameFormulaEnvironment(left: FormulaFunctionRegistryReadView, right: FormulaFunctionRegistryReadView): boolean {
  if (left === right) return true;
  const first = capturedPacks.get(left), second = capturedPacks.get(right);
  return first !== undefined && second !== undefined && readEnvironmentNumeric(left) === readEnvironmentNumeric(right) && equalData(first, second);
}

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
export function createFormulaEnvironment(packs: readonly FormulaFunctionPack[], numericBackend?: NumericBackend): FormulaFunctionRegistryReadView {
  const captured = capturePackData(packs.map(({name, functions, localeBundles, signatures}) => ({name, functions, localeBundles, signatures})));
  const registry = createFormulaFunctionRegistry(captured, {includeDefaultPacks: false});
  const view = Object.create(null) as FormulaFunctionRegistryReadView;
  for (const method of Object.keys(READ_METHODS) as (keyof FormulaFunctionRegistryReadView)[]) {
    Object.defineProperty(view, method, {
      value: Object.freeze(registry[method].bind(registry)), enumerable: true,
    });
  }
  capturedPacks.set(view, captured);
  numericBackends.set(view, numericBackend === undefined ? numberBackend : createOwnedNumericBackend(numericBackend));
  return Object.freeze(view);
}
