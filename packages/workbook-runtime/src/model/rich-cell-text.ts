import {settleRecordFormat} from "../features/authored-format-base";
import {DEFAULT_CELL_FONT_SIZE} from "@msheet/core/cell-format";
import type {ColorSpec} from "@msheet/core/colors";
import type {CellFormat, CellTextRunFont} from "@msheet/core/types";
import type {Immutable} from "../internal/owned-data";
import {equalData} from "../internal/equal-data";
import {canonicalizeTextRuns} from "./document-text-runs";
import type {CellContent} from "./workbook";

export const RUN_CELL_FONT_KEYS = ["bold", "italic", "underline", "strikethrough", "fontFamily", "fontSize", "textColor"] as const;

/** vertAlign has no whole-cell representation. Absent overrides keep the base. */
export function promoteFirstRunFont(content: Immutable<CellContent> | undefined, base: Immutable<CellFormat> | undefined): Immutable<CellFormat> | undefined {
  const font = content?.kind === "literal" ? content.runs?.[0]?.font : undefined;
  if (!font) return base;
  const overrides = Object.fromEntries(RUN_CELL_FONT_KEYS.filter(key => font[key] !== undefined).map(key => [key, font[key]]));
  return Object.keys(overrides).length ? {...base, ...overrides} : base;
}

/** Keep the promoted value available to callers that preserve sparse inheritance
 * when promotion leaves their effective base unchanged. */
export function promoteAndSettle(content: Immutable<CellContent> | undefined, base: Immutable<CellFormat> | undefined,
  axisBase: Immutable<CellFormat> | undefined) {
  const promoted = promoteFirstRunFont(content, base);
  return {promoted, settled: settleRecordFormat(promoted, axisBase)};
}

export function stripRunFontKeys(content: Immutable<CellContent>, keys: readonly (keyof CellTextRunFont)[]): Immutable<CellContent> {
  if (content.kind !== "literal" || !content.runs || !keys.length) return content;
  const {runs: oldRuns, ...plain} = content;
  const runs = canonicalizeTextRuns(oldRuns.map(run => ({text: run.text, ...(run.font ? {font: Object.fromEntries(Object.entries(run.font).filter(([key]) => !keys.includes(key as keyof CellTextRunFont)))} : {})})));
  const next = runs ? {...plain, runs} : plain;
  return equalData(content, next) ? content : next;
}

/** Only fonted runs freeze changed effective fields; fontless runs follow the new base.
 * The default family has no authored representation and therefore cannot be frozen. */
export function freezeRunFonts(content: Immutable<CellContent>, oldFormat: Immutable<CellFormat> | undefined,
  newFormat: Immutable<CellFormat> | undefined, defaultTextColor: ColorSpec = "#000000", hyperlink = false): Immutable<CellContent> {
  if (content.kind !== "literal" || !content.runs) return content;
  const defaults = {bold: false, italic: false, underline: false, strikethrough: false, fontSize: DEFAULT_CELL_FONT_SIZE, textColor: defaultTextColor};
  const frozen: Record<string, unknown> = {};
  for (const key of RUN_CELL_FONT_KEYS) {
    if (key === "textColor" && hyperlink) continue;
    const oldValue = oldFormat?.[key] ?? (key === "fontFamily" ? undefined : defaults[key]);
    const newValue = newFormat?.[key] ?? (key === "fontFamily" ? undefined : defaults[key]);
    if (oldValue !== undefined && !equalData(oldValue, newValue)) frozen[key] = oldValue;
  }
  const {runs: oldRuns, ...plain} = content;
  const runs = canonicalizeTextRuns(oldRuns.map(run => run.font ? {...run, font: {...frozen, ...run.font}} : run));
  return runs ? {...plain, runs} : plain;
}

/** Replace a known value span. The old number's first character owns its new font. */
export function rewriteTextRunSpan(previous: Immutable<CellContent>, next: Immutable<CellContent>, start: number, end: number): Immutable<CellContent> | undefined {
  if (previous.kind !== "literal" || !previous.runs || typeof previous.value !== "string"
    || next.kind !== "literal" || next.source?.kind !== "text" || typeof next.value !== "string"
    || start < 0 || end <= start || end > previous.value.length) return undefined;
  const prefix = previous.value.slice(0, start), suffix = previous.value.slice(end);
  if (!next.value.startsWith(prefix) || !next.value.endsWith(suffix) || next.value.length < prefix.length + suffix.length) return undefined;
  const replacement = next.value.slice(start, next.value.length - suffix.length);
  let offset = 0;
  const runs = previous.runs.flatMap(run => {
    const from = offset, to = offset + run.text.length; offset = to;
    const pieces = [];
    if (from < start) pieces.push({...run, text: run.text.slice(0, Math.min(to, start) - from)});
    if (from <= start && to > start) pieces.push({...run, text: replacement});
    if (to > end) pieces.push({...run, text: run.text.slice(Math.max(from, end) - from)});
    return pieces;
  });
  if (runs.map(run => run.text).join("") !== next.value) return undefined;
  const canonical = canonicalizeTextRuns(runs);
  return canonical ? {...next, runs: canonical} : next;
}
