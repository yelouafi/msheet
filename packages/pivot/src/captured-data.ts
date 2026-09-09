import { ErrorType, SpreadsheetError } from "@msheet/core/errors";
import {reservePivotCells, type PivotAllocationBudget} from "./allocation";

/** Own plain Pivot data crossing a staged job boundary. Do not retain caller
 * records, invoke accessors, or accept arbitrary mutable class instances. */
export function capturePivotData<T>(input: T, allocation?: PivotAllocationBudget): T {
  const active = new Set<object>();
  function copy(value: unknown): unknown {
    if (value === null || typeof value !== "object") {
      if (typeof value === "function" || typeof value === "symbol") {
        throw new TypeError("Pivot data must contain only data values.");
      }
      return value;
    }
    if (active.has(value)) throw new TypeError("Pivot data cannot contain cycles.");
    if (value instanceof SpreadsheetError) {
      reservePivotCells(allocation, 1);
      const type = Object.getOwnPropertyDescriptor(value, "type");
      const message = Object.getOwnPropertyDescriptor(value, "message");
      if (!type || !("value" in type) || (message && !("value" in message))) {
        throw new TypeError("Pivot data cannot contain accessors.");
      }
      if (!Object.values(ErrorType).includes(type.value) || (message?.value !== undefined && typeof message.value !== "string")) {
        throw new TypeError("Invalid Pivot spreadsheet error.");
      }
      return new SpreadsheetError(type.value, message?.value);
    }
    if (!Array.isArray(value) && Object.getPrototypeOf(value) !== Object.prototype && Object.getPrototypeOf(value) !== null) {
      throw new TypeError("Pivot data must contain only plain records and arrays.");
    }
    active.add(value);
    // Reserve array slots before enumerating keys: a sparse array can have a
    // huge length despite having only a few own properties.
    if (Array.isArray(value)) reservePivotCells(allocation, value.length + 1);
    const keys = Reflect.ownKeys(value);
    if (!Array.isArray(value)) reservePivotCells(allocation, keys.length + 1);
    const result: object = Array.isArray(value) ? [] : {};
    for (const key of keys) {
      if (Array.isArray(value) && key === "length") continue;
      if (typeof key === "symbol") throw new TypeError("Pivot data cannot contain symbol keys.");
      const descriptor = Object.getOwnPropertyDescriptor(value, key)!;
      if (!("value" in descriptor)) throw new TypeError("Pivot data cannot contain accessors.");
      Object.defineProperty(result, key, {value: copy(descriptor.value), enumerable: true, writable: true, configurable: true});
    }
    if (Array.isArray(value)) (result as unknown[]).length = value.length;
    active.delete(value);
    return result;
  }
  return copy(input) as T;
}
