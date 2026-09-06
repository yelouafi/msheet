import { ErrorType } from "@msheet/core/errors";
import { ownData, type Immutable } from "../internal/owned-data";
import type { StoredValue } from "./value";

const errors = new Set<string>(Object.values(ErrorType));

/** Decode the format-neutral plain value contract, without instantiating mutable
 * domain errors or accepting raw JS numbers as canonical spreadsheet numbers. */
export function decodeDocumentValue(input: unknown): Immutable<StoredValue> {
  if (input === null || typeof input === "string" || typeof input === "boolean") return input;
  if (!input || typeof input !== "object" || Array.isArray(input)) throw new TypeError("Invalid document cell value.");
  const prototype = Object.getPrototypeOf(input);
  if (prototype !== null && prototype !== Object.prototype) throw new TypeError("Document values must be plain data.");
  const fields = Object.getOwnPropertyDescriptors(input);
  const value: Record<string, unknown> = Object.create(null);
  for (const key of Reflect.ownKeys(fields)) {
    if (typeof key !== "string" || !["kind", "value", "type", "message"].includes(key) || !("value" in fields[key])) {
      throw new TypeError("Invalid document value field.");
    }
    value[key] = fields[key].value;
  }
  if (value.kind === "number") {
    if (Object.keys(value).some(key => key !== "kind" && key !== "value")
      || typeof value.value !== "number" || !Number.isFinite(value.value)) throw new TypeError("Invalid document numeric value.");
    return ownData({kind: "number", value: Object.is(value.value, -0) ? 0 : value.value});
  }
  if (value.kind === "error") {
    if (Object.keys(value).some(key => !["kind", "type", "message"].includes(key))
      || typeof value.type !== "string" || !errors.has(value.type)
      || (value.message !== undefined && typeof value.message !== "string")) throw new TypeError("Invalid document error value.");
    return ownData({kind: "error", type: value.type as ErrorType,
      ...(value.message === undefined ? {} : {message: value.message})});
  }
  throw new TypeError("Unknown document cell value kind.");
}
