/** Read only own plain data fields. Unknown fields and accessors reject before
 * nested payloads are examined; no domain instances enter the document schema. */
export function readDocumentRecord(input: unknown, allowed: readonly string[]): Readonly<Record<string, unknown>> {
  if (!input || typeof input !== "object" || Array.isArray(input)) throw new TypeError("Expected a document record.");
  const prototype = Object.getPrototypeOf(input);
  if (prototype !== null && prototype !== Object.prototype) throw new TypeError("Document records must be plain data.");
  const fields = Object.getOwnPropertyDescriptors(input), result: Record<string, unknown> = Object.create(null);
  for (const key of Reflect.ownKeys(fields)) {
    if (typeof key !== "string" || !allowed.includes(key) || !("value" in fields[key])) throw new TypeError("Invalid document record field.");
    result[key] = fields[key].value;
  }
  return result;
}
