import { SpreadsheetError } from "@msheet/core/errors";
import { ownData, type Immutable } from "../internal/owned-data";
import { restoreValue, storeValue, type StoredDomain, type StoredError } from "./value";

/** Encode domain records containing spreadsheet errors before publication.
 * This establishes data ownership, not feature-schema validity. Schemas using
 * this codec reserve the {kind: "error"} record for stored spreadsheet errors. */
export function storeDomainData<T>(input: T): Immutable<StoredDomain<T>> {
  const active = new Set<object>();
  const copies = new Map<object, unknown>();
  function visit(value: unknown): unknown {
    if (!value || typeof value !== "object") return value;
    if (value instanceof SpreadsheetError) return storeValue(value);
    if (active.has(value)) throw new TypeError("Domain data must be acyclic.");
    if (copies.has(value)) return copies.get(value);
    const array = Array.isArray(value), prototype = Object.getPrototypeOf(value);
    if (prototype !== null && prototype !== Object.prototype && !(array && prototype === Array.prototype)) {
      throw new TypeError("Domain data requires plain records and arrays.");
    }
    const result: Record<string, unknown> | unknown[] = array ? [] : Object.create(null);
    active.add(value);
    copies.set(value, result);
    for (const key of Reflect.ownKeys(value)) {
      if (typeof key === "symbol") throw new TypeError("Domain data cannot contain symbol keys.");
      const descriptor = Object.getOwnPropertyDescriptor(value, key)!;
      if (!("value" in descriptor)) throw new TypeError("Domain data cannot contain accessors.");
      if (array && key === "length") continue;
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
