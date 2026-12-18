import type {CellTextRun, CellTextRunFont} from "@msheet/core/types";
import {normalizeColorSpec} from "@msheet/core/colors";
import {equalData} from "../internal/equal-data";
import type {CalculationBudget} from "./calculation-limits";
import {readDocumentRecord} from "./document-record";

function decodeFont(input: unknown): CellTextRunFont | undefined {
  const fields = readDocumentRecord(input, ["bold", "italic", "underline", "strikethrough", "fontFamily", "fontSize", "textColor", "vertAlign"]);
  const font: Record<string, unknown> = {};
  for (const [key, value] of Object.entries(fields)) {
    const valid = key === "textColor" ? value !== undefined && value !== null
      : key === "fontFamily" ? typeof value === "string"
      : key === "fontSize" ? typeof value === "number" && Number.isFinite(value)
      : key === "vertAlign" ? value === "superscript" || value === "subscript" : typeof value === "boolean";
    if (!valid) throw new TypeError(`Invalid rich text font property: ${key}.`);
    font[key] = key === "textColor" ? normalizeColorSpec(value) : value;
  }
  return Object.keys(font).length ? font : undefined;
}

/** Native, adapter and clipboard content share this boundary and canonical form.
 * Compare with value, not input: explicit text inputs can start with an apostrophe. */
export function decodeDocumentTextRuns(input: unknown, value: string, budget: CalculationBudget): readonly CellTextRun[] | undefined {
  if (!Array.isArray(input) || input.length === 0) throw new TypeError("Invalid rich text runs.");
  budget.charge("maxMaterializedCells", input.length);
  const runs: CellTextRun[] = [];
  let text = "";
  for (const item of input) {
    const run = readDocumentRecord(item, ["text", "font"]);
    if (typeof run.text !== "string" || run.text.length === 0) throw new TypeError("Invalid rich text run text.");
    budget.charge("maxExpressionSteps", run.text.length);
    text += run.text;
    const font = run.font === undefined ? undefined : decodeFont(run.font);
    runs.push({text: run.text, ...(font === undefined ? {} : {font})});
  }
  if (text !== value) throw new TypeError("Rich text runs disagree with the literal value.");
  return canonicalizeTextRuns(runs);
}

/** Shared command/decode normal form. Commands supply valid run text and fonts. */
export function canonicalizeTextRuns(input: readonly CellTextRun[]): readonly CellTextRun[] | undefined {
  const runs: CellTextRun[] = [];
  for (const run of input) {
    if (!run.text) continue;
    const font = run.font && Object.keys(run.font).length ? run.font : undefined;
    const previous = runs.at(-1);
    if (previous && equalData(previous.font, font)) runs[runs.length - 1] = {...previous, text: previous.text + run.text};
    else runs.push({text: run.text, ...(font === undefined ? {} : {font})});
  }
  return runs.length === 0 || runs.length === 1 && !runs[0].font ? undefined : runs;
}
