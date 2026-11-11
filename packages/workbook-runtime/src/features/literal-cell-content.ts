import {ownData, type Immutable} from "../internal/owned-data";
import type {CellContent} from "../model/workbook";
import type {StoredValue} from "../model/value";

/** Preserve a captured typed value without parsing its formatted display text. */
export function literal(value: Immutable<StoredValue>): Immutable<CellContent> {
  const input = value === null ? "" : typeof value === "string" ? value : typeof value === "boolean" ? value ? "TRUE" : "FALSE"
    : value.kind === "number" ? String(value.value) : value.type;
  return ownData({kind: "literal", input, value});
}
