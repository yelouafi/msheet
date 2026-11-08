import { labelToCoord, letterToCol } from "@msheet/core/cell-address";
import { getNamedRangeStorageKey } from "@msheet/core/named-ranges";
import { normalizeBounds } from "@msheet/core/bounds";
import { ownData } from "@msheet/core/owned-data";
import type { Immutable } from "@msheet/core/owned-data";
import type { CellRange, SelectionRange } from "@msheet/core/types";
import { CalculationLimitError, type WorkbookSnapshot } from "@msheet/workbook-runtime";

export type WorkbookReferenceInputResult =
  | {readonly ok: true; readonly sheetId: string; readonly range: Immutable<CellRange>; readonly whole?: SelectionRange["whole"]}
  | {readonly ok: false; readonly code: "empty" | "invalidReference" | "unknownName" | "unknownSheet" | "calculationLimit"};

/** Resolve one rectangular input against a captured workbook. Multi-area and
 * computed names cannot silently collapse to their bounding rectangle. */
export function resolveWorkbookReferenceInput(workbook: WorkbookSnapshot, activeSheetId: string, input: string): WorkbookReferenceInputResult {
  if (typeof input !== "string") return {ok: false, code: "invalidReference"};
  const value = input.trim().replace(/^=/, "").trim();
  if (!value) return {ok: false, code: "empty"};
  let sheetName: string | undefined, reference = value;
  if (value.startsWith("'")) {
    const match = /^'((?:[^']|'')*)'\s*!\s*(.+)$/.exec(value);
    if (!match) return {ok: false, code: "invalidReference"};
    sheetName = match[1].replace(/''/g, "'"); reference = match[2].trim();
  } else if (value.includes("!")) {
    const parts = value.split("!");
    if (parts.length !== 2 || !parts[0].trim() || parts[0].includes("'")) return {ok: false, code: "invalidReference"};
    sheetName = parts[0].trim(); reference = parts[1].trim();
  }
  const sheet = sheetName === undefined ? workbook.sheets.find(sheet => sheet.id === activeSheetId)
    : workbook.sheets.find(sheet => sheet.name.toUpperCase() === sheetName.toUpperCase());
  if (!sheet) return {ok: false, code: "unknownSheet"};
  const finish = (sheetId: string, range: Immutable<CellRange>, whole?: SelectionRange["whole"]): WorkbookReferenceInputResult => {
    const target = workbook.sheets.find(sheet => sheet.id === sheetId);
    if (!target) return {ok: false, code: "unknownSheet"};
    if (![range.start, range.end].every(coord => Number.isSafeInteger(coord.row) && Number.isSafeInteger(coord.col)
      && coord.row >= 0 && coord.col >= 0 && coord.row < target.rows && coord.col < target.columns)) return {ok: false, code: "invalidReference"};
    const bounds = normalizeBounds(range);
    return ownData({ok: true, sheetId, range: {start: bounds.topLeft, end: bounds.bottomRight}, whole});
  };
  const parts = reference.split(":").map(part => part.trim());
  if (sheetName === undefined && (Object.hasOwn(workbook.namedRanges, getNamedRangeStorageKey(reference))
    || Object.hasOwn(workbook.namedRanges, getNamedRangeStorageKey(reference, {kind: "worksheet", sheetId: activeSheetId})))) {
    try {
      const named = workbook.staticNamedReference(activeSheetId, reference);
      if (named.status !== "resolved" || named.areas.length !== 1) return {ok: false, code: "invalidReference"};
      return finish(named.areas[0].sheetId, named.areas[0].range);
    } catch (error) {
      if (error instanceof CalculationLimitError) return {ok: false, code: "calculationLimit"};
      throw error;
    }
  }
  if (parts.length <= 2 && parts.every(part => /^\$?[A-Z]+\$?\d+$/i.test(part))) {
    const coords = parts.map(part => labelToCoord(part.replace(/\$/g, "").toUpperCase()));
    if (coords.some(coord => !coord)) return {ok: false, code: "invalidReference"};
    return finish(sheet.id, {start: coords[0]!, end: coords[coords.length - 1]!});
  }
  if (parts.length === 2 && parts.every(part => /^\$?[A-Z]+$/i.test(part)))
    return finish(sheet.id, {start: {row: 0, col: letterToCol(parts[0].replace(/\$/g, "").toUpperCase())},
      end: {row: sheet.rows - 1, col: letterToCol(parts[1].replace(/\$/g, "").toUpperCase())}}, "columns");
  if (parts.length === 2 && parts.every(part => /^\$?\d+$/.test(part)))
    return finish(sheet.id, {start: {row: Number(parts[0].replace(/\$/g, "")) - 1, col: 0},
      end: {row: Number(parts[1].replace(/\$/g, "")) - 1, col: sheet.columns - 1}}, "rows");
  if (sheetName !== undefined || parts.length !== 1) return {ok: false, code: "invalidReference"};
  try {
    const named = workbook.staticNamedReference(activeSheetId, reference);
    if (named.status === "unresolved") return {ok: false, code: named.reason === "missingName" ? "unknownName" : "invalidReference"};
    if (named.areas.length !== 1) return {ok: false, code: "invalidReference"};
    return finish(named.areas[0].sheetId, named.areas[0].range);
  } catch (error) {
    if (error instanceof CalculationLimitError) return {ok: false, code: "calculationLimit"};
    throw error;
  }
}
