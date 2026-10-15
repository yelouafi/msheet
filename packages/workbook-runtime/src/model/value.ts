import { ErrorType, SpreadsheetError } from "@msheet/core/errors";
import type { CellValue } from "@msheet/core/types";
import type { Immutable } from "../internal/owned-data";
import {documentValueFromFields, type DocumentValueFields} from "./document-value";

export interface StoredError {
  readonly kind: "error";
  readonly type: ErrorType;
  readonly message?: string;
}
export type StoredValue = Exclude<CellValue, SpreadsheetError> | StoredError;

/** Translate error instances inside domain types to immutable plain data. */
export type StoredDomain<T> = T extends SpreadsheetError ? StoredError
  : T extends object ? { [Key in keyof T]: StoredDomain<T[Key]> } : T;

const errorTypes = new Set<string>(Object.values(ErrorType));

function dataField(value: object, key: string): unknown {
  const descriptor = Object.getOwnPropertyDescriptor(value, key);
  if (descriptor && !("value" in descriptor)) throw new TypeError("Cell values cannot contain accessors.");
  return descriptor?.value;
}

/** Own values from the existing formula/domain libraries at the runtime edge. */
export function storeValue(value: CellValue): Immutable<StoredValue> {
  return documentValueFromFields(storeValueFields(value));
}

/** Validate domain scalars once for logical values and private result channels. */
export function storeValueFields(value: CellValue): DocumentValueFields {
  if (value === null || typeof value === "string" || typeof value === "boolean") return ["scalar", value];
  if (!value || typeof value !== "object") throw new TypeError("Invalid cell value.");
  if (value instanceof SpreadsheetError) {
    const type = dataField(value, "type");
    const message = dataField(value, "message");
    if (typeof type !== "string" || !errorTypes.has(type) || (message !== undefined && typeof message !== "string")) {
      throw new TypeError("Invalid spreadsheet error.");
    }
    return ["error", type as ErrorType, message as string | undefined];
  }
  if (dataField(value, "kind") !== "number") throw new TypeError("Invalid numeric value.");
  const numeric = dataField(value, "value");
  if (typeof numeric !== "number" || !Number.isFinite(numeric)) throw new TypeError("Numeric cell values must be finite.");
  return ["number", Object.is(numeric, -0) ? 0 : numeric];
}

/** Return a detached domain value. No mutable instance is retained by a version. */
export function restoreValue(value: Immutable<StoredValue>): CellValue {
  if (value === null || typeof value !== "object") return value;
  return value.kind === "error"
    ? new SpreadsheetError(value.type, value.message)
    : { kind: "number", value: value.value };
}
