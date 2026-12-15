import {ownData, type Immutable} from "@msheet/core/owned-data";
import {getNamedRangeStorageKey} from "@msheet/core/named-ranges";
import {normalizeBounds} from "@msheet/core/bounds";
import {
  CalculationLimitError,
  type ChartRangeReference,
  type WorkbookSnapshot,
} from "@msheet/workbook-runtime";
import type {SelectionRange} from "@msheet/core/types";
import {resolveWorkbookReferenceInput, resolveWorkbookReferenceArea} from "./workbook-reference-input";
import {formatCellRange} from "./conditional-format-ranges";

export type WorkbookChartReferenceInputResult =
  | {readonly ok: true; readonly reference: Immutable<ChartRangeReference>}
  | {readonly ok: false; readonly code: "empty" | "invalidReference" | "unknownName" | "unknownSheet" | "calculationLimit" | "multipleSheets" | "expectedVector" | "expectedCell" | "wholeAxisUnsupported"};

/** Chart roles retain ordered areas on one worksheet; source names may separately span worksheets. */
export function resolveWorkbookChartReferenceInput(workbook: WorkbookSnapshot, sheetId: string, input: string,
  role: "source" | "vector" | "cell" = "source"): WorkbookChartReferenceInputResult {
  const invalid = (): WorkbookChartReferenceInputResult => ({ok: false, code: "invalidReference"});
  if (typeof input !== "string" || !["source", "vector", "cell"].includes(role)) return invalid();
  let text = input.trim().replace(/^=/, "").trim();
  if (!text) return {ok: false, code: "empty"};
  if (text.startsWith("(") && text.endsWith(")")) text = text.slice(1, -1).trim();
  const parts: string[] = [];
  let quoted = false, start = 0;
  for (let index = 0; index < text.length; index++) {
    const char = text[index];
    if (char === "'") {
      if (quoted && text[index + 1] === "'") {index++; continue;}
      quoted = !quoted;
    } else if (!quoted && (char === "," || char === ";")) {parts.push(text.slice(start, index).trim()); start = index + 1;}
    else if (!quoted && (char === "(" || char === ")")) return invalid();
  }
  parts.push(text.slice(start).trim());
  if (quoted || parts.some(part => !part)) return invalid();
  const areas: {sheetId: string; range: Immutable<SelectionRange>}[] = [];
  try {
    for (const part of parts) {
      const isName = Object.hasOwn(workbook.namedRanges, getNamedRangeStorageKey(part))
        || Object.hasOwn(workbook.namedRanges, getNamedRangeStorageKey(part, {kind: "worksheet", sheetId}));
      if (isName) {
        const result = workbook.staticNamedReference(sheetId, part);
        if (result.status !== "resolved") return invalid();
        for (const area of result.areas) {
          const resolved = resolveWorkbookReferenceArea(workbook, area.sheetId, area.range);
          if (!resolved.ok) return resolved;
          if (resolved.whole) return {ok: false, code: "wholeAxisUnsupported"};
          areas.push({sheetId: resolved.sheetId, range: resolved.range});
        }
      } else {
        const result = resolveWorkbookReferenceInput(workbook, sheetId, part);
        if (!result.ok) return result;
        if (result.whole) return {ok: false, code: "wholeAxisUnsupported"};
        areas.push({sheetId: result.sheetId, range: result.range});
      }
    }
  } catch (error) {
    if (error instanceof CalculationLimitError) return {ok: false, code: "calculationLimit"};
    throw error;
  }
  if (!areas.length) return invalid();
  if (areas.some(area => area.sheetId !== areas[0].sheetId)) return {ok: false, code: "multipleSheets"};
  const sheet = workbook.sheets.find(sheet => sheet.id === areas[0].sheetId);
  if (!sheet) return {ok: false, code: "unknownSheet"};
  const ranges = areas.map(area => {const bounds = normalizeBounds(area.range); return {start: bounds.topLeft, end: bounds.bottomRight};});
  if (ranges.some(range => [range.start, range.end].some(cell => !Number.isSafeInteger(cell.row) || !Number.isSafeInteger(cell.col)
    || cell.row < 0 || cell.col < 0 || cell.row >= sheet.rows || cell.col >= sheet.columns))) return invalid();
  if (role === "cell" && (ranges.length !== 1 || ranges[0].start.row !== ranges[0].end.row || ranges[0].start.col !== ranges[0].end.col))
    return {ok: false, code: "expectedCell"};
  if (role === "vector" && ranges.some(range => range.start.row !== range.end.row && range.start.col !== range.end.col))
    return {ok: false, code: "expectedVector"};
  return ownData({ok: true, reference: ranges.length === 1 ? {sheetId: sheet.id, range: ranges[0]} : {sheetId: sheet.id, areas: ranges}});
}

/** Local text is paired with an explicit worksheet identity in editor state. */
export function formatWorkbookChartReference(reference: Immutable<ChartRangeReference>): string {
  return (reference.areas ?? [reference.range]).map(formatCellRange).join(",");
}
