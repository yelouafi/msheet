import { ErrorType, SpreadsheetError } from "@msheet/core/errors";

/** Own plain Pivot data crossing a staged job boundary. Do not retain caller
 * records, invoke accessors, or accept arbitrary mutable class instances. */
export function capturePivotData<T>(input: T): T {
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
    const result: object = Array.isArray(value) ? [] : {};
    for (const key of Reflect.ownKeys(value)) {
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
