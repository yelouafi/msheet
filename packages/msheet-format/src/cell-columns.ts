import {NativeWorkbookFormatError} from "./native-envelope";

/** Structural JSON machinery only: no spreadsheet/runtime dependencies. */
export function invalidWire(message: string): never {
  throw new NativeWorkbookFormatError("invalid-document", message);
}
export function object(value: unknown): Record<string, unknown> {
  if (!value || typeof value !== "object" || Array.isArray(value)) invalidWire("Expected a native document object.");
  return value as Record<string, unknown>;
}
export function keys(value: Record<string, unknown>, required: readonly string[]) {
  if (Object.keys(value).length !== required.length || required.some(key => !Object.hasOwn(value, key)))
    invalidWire("Invalid native document fields.");
}
export function array(value: unknown): unknown[] {
  if (!Array.isArray(value)) invalidWire("Expected a native document column.");
  return value;
}
/** Authored records can contain own undefined before graph encoding. Envelope,
 * replay and encoded-page callers keep strict JSON validation by default. */
export function assertJson(value: unknown, ancestors = new Set<object>(), allowUndefined = false): void {
  if (value === undefined && allowUndefined) return;
  if (value === null || typeof value === "string" || typeof value === "boolean") return;
  if (typeof value === "number" && Number.isFinite(value) && !Object.is(value, -0)) return;
  if (value && typeof value === "object") {
    if (ancestors.has(value)) invalidWire("Native document contains a non-JSON value.");
    ancestors.add(value);
  }
  if (Array.isArray(value)) {
    for (let index = 0; index < value.length; index++) assertJson(value[index], ancestors, allowUndefined);
    ancestors.delete(value);
    return;
  }
  if (value && typeof value === "object" && [null, Object.prototype].includes(Object.getPrototypeOf(value))) {
    for (const entry of Object.values(value)) assertJson(entry, ancestors, allowUndefined);
    ancestors.delete(value);
    return;
  }
  invalidWire("Native document contains a non-JSON value.");
}
export function fresh<T>(value: T): T {return JSON.parse(JSON.stringify(value)) as T;}

export class InternTable<T> {
  readonly entries: T[] = [];
  readonly #indices = new Map<string, number>();
  add(value: T): number {
    const key = JSON.stringify(value), existing = this.#indices.get(key);
    if (existing !== undefined) return existing;
    const index = this.entries.length;
    this.entries.push(value); this.#indices.set(key, index);
    return index;
  }
}
export function internEntry<T>(table: readonly T[], index: unknown): T {
  if (typeof index !== "number" || !Number.isSafeInteger(index) || index < 0 || index >= table.length)
    invalidWire("Native document intern index is out of range.");
  return fresh(table[index]);
}
export interface Coordinate {row: number; col: number}
function coordinate(value: unknown): value is number {
  return typeof value === "number" && Number.isSafeInteger(value) && value >= 0;
}
/** Flat triples; adjacency is checked in the original list order. */
export function appendRun(runs: number[], record: Coordinate, previous?: Coordinate): void {
  if (!coordinate(record.row) || !coordinate(record.col)) invalidWire("Invalid native cell coordinate.");
  if (previous && record.row === previous.row && record.col === previous.col + 1) runs[runs.length - 1]++;
  else runs.push(record.row, record.col, 1);
}
export function encodeRuns(records: Iterable<Coordinate>): number[] {
  const runs: number[] = [];
  let previous: Coordinate | undefined;
  for (const record of records) {
    appendRun(runs, record, previous);
    previous = record;
  }
  return runs;
}
/** Check totals before expanding, so a corrupt count never allocates a giant list. */
export function decodeRuns(input: unknown, lengths: readonly number[]): Iterable<Coordinate> & {readonly length: number} {
  const runs = array(input);
  if (runs.length % 3 !== 0) invalidWire("Invalid native coordinate runs.");
  let total = 0;
  for (let index = 0; index < runs.length; index += 3) {
    const row = runs[index], col = runs[index + 1], count = runs[index + 2];
    if (!coordinate(row) || !coordinate(col) || !coordinate(count) || count < 1 || col > Number.MAX_SAFE_INTEGER - (count - 1))
      invalidWire("Native coordinate run overflows or is invalid.");
    total += count;
    if (!Number.isSafeInteger(total)) invalidWire("Native coordinate run overflows or is invalid.");
  }
  if (lengths.some(length => length !== total)) invalidWire("Native column length does not match coordinate runs.");
  return {length: total, *[Symbol.iterator]() {
    for (let index = 0; index < runs.length; index += 3) {
      const row = runs[index] as number, col = runs[index + 1] as number, count = runs[index + 2] as number;
      for (let offset = 0; offset < count; offset++) yield {row, col: col + offset};
    }
  }};
}

export type ColumnValue = null | string | boolean | number | [number];
export interface ErrorEntry {type: string; message?: string}
/** An error is a one-element index tuple; primitive text can never be a tag. */
export class ValueColumns {
  readonly errors = new InternTable<ErrorEntry>();
  encode(value: unknown): ColumnValue {
    if (value === null || typeof value === "string" || typeof value === "boolean") return value;
    const record = object(value);
    if (record.kind === "number") {
      keys(record, ["kind", "value"]);
      if (typeof record.value !== "number" || !Number.isFinite(record.value)) invalidWire("Invalid native numeric value.");
      return record.value;
    }
    keys(record, Object.hasOwn(record, "message") ? ["kind", "type", "message"] : ["kind", "type"]);
    if (record.kind !== "error" || typeof record.type !== "string" || (Object.hasOwn(record, "message") && typeof record.message !== "string"))
      invalidWire("Invalid native error value.");
    return [this.errors.add({type: record.type, ...(Object.hasOwn(record, "message") ? {message: record.message as string} : {})})];
  }
}
export function decodeErrors(input: unknown): ErrorEntry[] {
  return array(input).map(value => {
    const record = object(value);
    keys(record, Object.hasOwn(record, "message") ? ["type", "message"] : ["type"]);
    if (typeof record.type !== "string" || (Object.hasOwn(record, "message") && typeof record.message !== "string"))
      invalidWire("Invalid native error table.");
    return record as unknown as ErrorEntry;
  });
}
export function decodeValue(value: unknown, errors: readonly ErrorEntry[]): unknown {
  if (value === null || typeof value === "string" || typeof value === "boolean") return value;
  if (typeof value === "number" && Number.isFinite(value)) return {kind: "number", value};
  if (Array.isArray(value) && value.length === 1) return {kind: "error", ...internEntry(errors, value[0])};
  return invalidWire("Invalid native typed value.");
}
/** Object key order is immaterial for literal-cache equality. */
export function equalJson(left: unknown, right: unknown): boolean {
  if (left === right) return true;
  if (!left || !right || typeof left !== "object" || typeof right !== "object") return false;
  if (Array.isArray(left) !== Array.isArray(right)) return false;
  const a = Object.keys(left), b = Object.keys(right);
  return a.length === b.length && a.every(key => Object.hasOwn(right, key) && equalJson(
    (left as Record<string, unknown>)[key], (right as Record<string, unknown>)[key]));
}
