import type { CellSource } from "@msheet/core/types";
import {createUnmeteredBudget} from "./calculation-limits";
import type { CalculationBudget } from "./calculation-limits";
import { decodeDocumentTextRuns } from "./document-text-runs";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CellContent } from "./workbook";
import type { StoredValue } from "./value";
import { readDocumentRecord } from "./document-record";
import { decodeDocumentValue } from "./document-value";

export function validateDocumentFormula(formula: unknown): asserts formula is string {
  if (typeof formula !== "string" || !formula.startsWith("=")) throw new TypeError("Invalid document formula content.");
}

/** Shared scalar agreement checks for logical records and validated page channels. */
export function validateDocumentSourceFields(kind: unknown, valueKind: unknown, fractionDigits?: unknown, isPercent?: unknown, temporalKind?: unknown): void {
  if (kind === "text" && valueKind === "string" || kind === "boolean" && valueKind === "boolean") return;
  if (kind === "number" && valueKind === "number" && typeof fractionDigits === "number" && Number.isSafeInteger(fractionDigits)
    && fractionDigits >= 0 && typeof isPercent === "boolean") return;
  if (kind === "temporal" && valueKind === "number" && ["date", "time", "date-time"].includes(temporalKind as string)) return;
  throw new TypeError("Document literal source does not match its value or has invalid metadata.");
}

function decodeSource(input: unknown, value: Immutable<StoredValue>): Exclude<CellSource, {kind: "formula"}> {
  const source = readDocumentRecord(input, ["kind", "fractionDigits", "isPercent", "temporalKind"]);
  const hasOnly = (...keys: string[]) => Object.keys(source).every(key => keys.includes(key));
  const valueKind = value && typeof value === "object" ? value.kind : typeof value;
  validateDocumentSourceFields(source.kind, valueKind, source.fractionDigits, source.isPercent, source.temporalKind);
  if ((source.kind === "text" || source.kind === "boolean") && hasOnly("kind")) return {kind: source.kind};
  if (source.kind === "number" && hasOnly("kind", "fractionDigits", "isPercent"))
    return {kind: "number", fractionDigits: source.fractionDigits as number, isPercent: source.isPercent as boolean};
  if (source.kind === "temporal" && hasOnly("kind", "temporalKind"))
    return {kind: "temporal", temporalKind: source.temporalKind as "date" | "time" | "date-time"};
  throw new TypeError("Document literal source does not match its value or has invalid metadata.");
}

/** Validate authored content without reparsing literals under the host locale or
 * evaluating formula text. Syntactically invalid formulas can legitimately have
 * saved error results; formula/result coherence is a separate loading step. */
export function decodeDocumentContent(input: unknown, budget: CalculationBudget = createUnmeteredBudget()): Immutable<CellContent> {
  const fields = decodeDocumentContentFields(input, budget);
  return typeof fields === "string" ? ownData({kind: "formula", formula: fields}) : fields;
}

/** Formula text is a validated field, before allocating its logical wrapper. */
export function decodeDocumentContentFields(input: unknown, budget: CalculationBudget = createUnmeteredBudget()): string | Immutable<Extract<CellContent, {kind: "literal"}>> {
  const content = readDocumentRecord(input, ["kind", "formula", "input", "value", "source", "runs"]);
  if (content.kind === "formula") {
    if (Object.keys(content).some(key => key !== "kind" && key !== "formula")) throw new TypeError("Invalid document formula content.");
    validateDocumentFormula(content.formula);
    return content.formula;
  }
  if (content.kind !== "literal" || Object.hasOwn(content, "formula") || typeof content.input !== "string") {
    throw new TypeError("Invalid document literal content.");
  }
  const value = decodeDocumentValue(content.value);
  const source = content.source === undefined ? undefined : decodeSource(content.source, value);
  if (content.runs !== undefined && (typeof value !== "string" || source?.kind !== "text"))
    throw new TypeError("Rich text requires a text literal.");
  const runs = content.runs === undefined ? undefined : decodeDocumentTextRuns(content.runs, value as string, budget);
  return ownData({kind: "literal", input: content.input, value, ...(source === undefined ? {} : {source}),
    ...(runs === undefined ? {} : {runs})});
}
