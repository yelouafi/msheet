import {isDependencyCapability} from "./dependency-trace";
import {isReadIndexPage} from "./read-index";
import {isStoredProgramRoot} from "./stored-program-root";
import {isCellStoreRoot} from "./cell-store-root";
import type { Immutable } from "./owned-data";

/** Explicit compatibility boundary for libraries that accept mutable data.
 * Only use on already owned plain data, and only for the requested subtree. */
export function detachData<T>(input: Immutable<T>): T {
  function copy(value: unknown): unknown {
    if (!value || typeof value !== "object") return value;
    // Opaque stores are immutable capabilities, not mutable domain records.
    if (isDependencyCapability(value) || isReadIndexPage(value) || isCellStoreRoot(value) || isStoredProgramRoot(value)) return value;
    if (Array.isArray(value)) return value.map(copy);
    return Object.fromEntries(Object.entries(value).map(([key, entry]) => [key, copy(entry)]));
  }
  return copy(input) as T;
}
