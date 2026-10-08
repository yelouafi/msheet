import { SpreadsheetError } from "@msheet/core/errors";
import { ownData, type Immutable } from "../internal/owned-data";
import { restoreValue, storeValue, type StoredDomain, type StoredError } from "./value";
import type { CalculationBudget } from "./calculation-limits";

/** Encode domain records containing spreadsheet errors before publication.
 * This establishes data ownership, not feature-schema validity. Schemas using
 * this codec reserve the {kind: "error"} record for stored spreadsheet errors.
 * A supplied command budget bounds traversal and copied slots, including holes
 * in sparse arrays. Feature decoders must still validate the owned result. */
export function storeDomainData<T>(input: T, budget?: CalculationBudget): Immutable<StoredDomain<T>> {
  const active = new Set<object>();
  const copies = new Map<object, unknown>();
  function visit(value: unknown): unknown {
    budget?.charge("maxExpressionSteps", 1);
    if (!value || typeof value !== "object") return value;
    if (active.has(value)) throw new TypeError("Domain data must be acyclic.");
    if (copies.has(value)) return copies.get(value);
    if (value instanceof SpreadsheetError) {
      budget?.charge("maxMaterializedCells", 3);
      const stored = storeValue(value);
      copies.set(value, stored);
      return stored;
    }
    const array = Array.isArray(value), prototype = Object.getPrototypeOf(value);
    if (prototype !== null && prototype !== Object.prototype && !(array && prototype === Array.prototype)) {
      throw new TypeError("Domain data requires plain records and arrays.");
    }
    // Reserve sparse array slots before copying any children. Counting only
    // present properties would let a tiny payload claim an enormous array.
    if (array) budget?.charge("maxMaterializedCells", (value as unknown[]).length);
    const result: Record<string, unknown> | unknown[] = array ? [] : Object.create(null);
    active.add(value);
    copies.set(value, result);
    for (const key of Reflect.ownKeys(value)) {
      if (typeof key === "symbol") throw new TypeError("Domain data cannot contain symbol keys.");
      const descriptor = Object.getOwnPropertyDescriptor(value, key)!;
      if (!("value" in descriptor)) throw new TypeError("Domain data cannot contain accessors.");
      if (array && key === "length") continue;
      const arrayIndex = array && /^(0|[1-9]\d*)$/.test(key) && Number(key) < (value as unknown[]).length;
      if (!arrayIndex) budget?.charge("maxMaterializedCells", 1);
      Object.defineProperty(result, key, {value: visit(descriptor.value), enumerable: true, configurable: true, writable: true});
    }
    if (array) (result as unknown[]).length = (value as unknown[]).length;
    active.delete(value);
    return result;
  }
  return ownData(visit(input)) as Immutable<StoredDomain<T>>;
}

/** Detach an owned subtree for a domain algorithm. Reconstituted error
 * instances are private to this invocation and never retained by a version. */
export function restoreDomainData<T>(input: Immutable<StoredDomain<T>>): T {
  function visit(value: unknown): unknown {
    if (!value || typeof value !== "object") return value;
    if (!Array.isArray(value) && Object.hasOwn(value, "kind") && (value as {kind: unknown}).kind === "error") {
      return restoreValue(value as StoredError);
    }
    if (Array.isArray(value)) return value.map(visit);
    return Object.fromEntries(Object.entries(value).map(([key, entry]) => [key, visit(entry)]));
  }
  return visit(input) as T;
}
