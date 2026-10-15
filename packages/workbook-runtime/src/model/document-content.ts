import type { CellSource } from "@msheet/core/types";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CellContent } from "./workbook";
import type { StoredValue } from "./value";
import { readDocumentRecord } from "./document-record";
import { decodeDocumentValue } from "./document-value";

function decodeSource(input: unknown, value: Immutable<StoredValue>): Exclude<CellSource, {kind: "formula"}> {
  const source = readDocumentRecord(input, ["kind", "fractionDigits", "isPercent", "temporalKind"]);
  const hasOnly = (...keys: string[]) => Object.keys(source).every(key => keys.includes(key));
  if (source.kind === "text" && hasOnly("kind") && typeof value === "string") return {kind: "text"};
  if (source.kind === "boolean" && hasOnly("kind") && typeof value === "boolean") return {kind: "boolean"};
  const numeric = value !== null && typeof value === "object" && value.kind === "number";
  if (source.kind === "number" && numeric && hasOnly("kind", "fractionDigits", "isPercent")
    && typeof source.fractionDigits === "number" && Number.isSafeInteger(source.fractionDigits) && source.fractionDigits >= 0
    && typeof source.isPercent === "boolean") return {kind: "number", fractionDigits: source.fractionDigits, isPercent: source.isPercent};
  if (source.kind === "temporal" && numeric && hasOnly("kind", "temporalKind")
    && (source.temporalKind === "date" || source.temporalKind === "time" || source.temporalKind === "date-time")) {
    return {kind: "temporal", temporalKind: source.temporalKind};
  }
  throw new TypeError("Document literal source does not match its value or has invalid metadata.");
}

/** Validate authored content without reparsing literals under the host locale or
 * evaluating formula text. Syntactically invalid formulas can legitimately have
 * saved error results; formula/result coherence is a separate loading step. */
export function decodeDocumentContent(input: unknown): Immutable<CellContent> {
  const fields = decodeDocumentContentFields(input);
  return typeof fields === "string" ? ownData({kind: "formula", formula: fields}) : fields;
}

/** Formula text is a validated field, before allocating its logical wrapper. */
export function decodeDocumentContentFields(input: unknown): string | Immutable<Extract<CellContent, {kind: "literal"}>> {
  const content = readDocumentRecord(input, ["kind", "formula", "input", "value", "source"]);
  if (content.kind === "formula") {
    if (Object.keys(content).some(key => key !== "kind" && key !== "formula")
      || typeof content.formula !== "string" || !content.formula.startsWith("=")) throw new TypeError("Invalid document formula content.");
    return content.formula;
  }
  if (content.kind !== "literal" || Object.hasOwn(content, "formula") || typeof content.input !== "string") {
    throw new TypeError("Invalid document literal content.");
  }
  const value = decodeDocumentValue(content.value);
  const source = content.source === undefined ? undefined : decodeSource(content.source, value);
  return ownData({kind: "literal", input: content.input, value, ...(source === undefined ? {} : {source})});
}
