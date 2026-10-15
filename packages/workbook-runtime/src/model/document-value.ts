import { ErrorType } from "@msheet/core/errors";
import { ownData, type Immutable } from "../internal/owned-data";
import type { StoredValue } from "./value";

const errors = new Set<string>(Object.values(ErrorType));

export function validateDocumentNumeric(value: unknown): asserts value is number {
  if (typeof value !== "number" || !Number.isFinite(value)) throw new TypeError("Invalid document numeric value.");
}
export function validateDocumentError(type: unknown, message: unknown): void {
  if (typeof type !== "string" || !errors.has(type) || (message !== undefined && typeof message !== "string"))
    throw new TypeError("Invalid document error value.");
}

export type DocumentValueFields = readonly ["scalar", null | boolean | string]
  | readonly ["number", number] | readonly ["error", ErrorType, string | undefined];

export function documentValueFromFields(fields: DocumentValueFields): Immutable<StoredValue> {
  if (fields[0] === "scalar") return fields[1];
  if (fields[0] === "number") return ownData({kind: "number", value: fields[1]});
  return ownData({kind: "error", type: fields[1], ...(fields[2] === undefined ? {} : {message: fields[2]})});
}

/** Decode the format-neutral plain value contract, without instantiating mutable
 * domain errors or accepting raw JS numbers as canonical spreadsheet numbers. */
export function decodeDocumentValue(input: unknown): Immutable<StoredValue> {
  return documentValueFromFields(decodeDocumentValueFields(input));
}

/** Shared boundary validation for logical values and private scalar writers. */
export function decodeDocumentValueFields(input: unknown): DocumentValueFields {
  if (input === null || typeof input === "string" || typeof input === "boolean") return ["scalar", input];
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
    if (Object.keys(value).some(key => key !== "kind" && key !== "value")) throw new TypeError("Invalid document numeric value.");
    validateDocumentNumeric(value.value);
    return ["number", Object.is(value.value, -0) ? 0 : value.value];
  }
  if (value.kind === "error") {
    if (Object.keys(value).some(key => !["kind", "type", "message"].includes(key))) throw new TypeError("Invalid document error value.");
    validateDocumentError(value.type, value.message);
    return ["error", value.type as ErrorType, value.message as string | undefined];
  }
  throw new TypeError("Unknown document cell value kind.");
}
