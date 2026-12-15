import {ownData, type Immutable} from "../internal/owned-data";
import type {CellContent} from "../model/workbook";
import type {StoredValue} from "../model/value";

/** Preserve a captured typed value without parsing its formatted display text.
 * Numeric input uses JavaScript's shortest round-trip string; editor text is
 * derived separately with localized, 15-significant-digit canonical formatting. */
export function literal(value: Immutable<StoredValue>): Immutable<CellContent> {
  const input = value === null ? "" : typeof value === "string" ? value : typeof value === "boolean" ? value ? "TRUE" : "FALSE"
    : value.kind === "number" ? String(value.value) : value.type;
  return ownData({kind: "literal", input, value});
}
