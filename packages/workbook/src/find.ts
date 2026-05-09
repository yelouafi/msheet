import { coordToLabel, parseKey } from "@msheet/core/cell-address";
import type { CellCoord, CellData, SelectionRange, Worksheet } from "@msheet/core/types";
import { normalizeBounds } from "@msheet/core/bounds";
import type { SpreadsheetDocumentState } from "./document-state";
import { formatCellDisplayValue } from "@msheet/formula/display-format";
import { getLocalizedCellEditorInput } from "@msheet/formula-language";
import type { FormulaFunctionRegistry } from "@msheet/formula-language";
import type { DateOrderPreference } from "@msheet/core/temporal";
import type { FormulaLanguageSetting } from "@msheet/formula/formula-locale";

export type SpreadsheetFindWithin = "sheet" | "workbook";
export type SpreadsheetFindLookIn = "formulas" | "values";
export type SpreadsheetFindSearchBy = "rows" | "columns";
export type SpreadsheetFindErrorCode = "empty" | "noMatch";

export interface SpreadsheetFindStart {
  sheetId: string;
  row: number;
  col: number;
}

export interface SpreadsheetFindOptions {
  query: string;
  sheetId?: string;
  within?: SpreadsheetFindWithin;
  lookIn?: SpreadsheetFindLookIn;
  searchBy?: SpreadsheetFindSearchBy;
  matchCase?: boolean;
  matchEntireCell?: boolean;
  range?: SelectionRange;
  startAfter?: SpreadsheetFindStart;
}

export interface SpreadsheetFindMatch {
  sheetId: string;
  sheetName: string;
  row: number;
  col: number;
  address: string;
  label: string;
  text: string;
  input: string;
}

export type SpreadsheetFindNextResult =
  | {
      ok: true;
      match: SpreadsheetFindMatch;
    }
  | {
      ok: false;
      code: SpreadsheetFindErrorCode;
    };

type FindDocument = Pick<SpreadsheetDocumentState, "sheets" | "sheetOrder" | "config">;

interface FindRuntimeOptions {
  locale?: string;
  dateOrderPreference: DateOrderPreference;
  decimalSeparator: string;
  thousandsSeparator: string;
  functionLanguage: FormulaLanguageSetting;
  functionRegistry: FormulaFunctionRegistry;
}

interface FindCandidate {
  sheet: Worksheet;
  row: number;
  col: number;
  cell: CellData;
}

function quoteSheetNameIfNeeded(name: string): string {
  return /^[A-Za-z_][A-Za-z0-9_.]*$/.test(name)
    ? name
    : `'${name.replace(/'/g, "''")}'`;
}

function isCoordInsideRange(coord: CellCoord, range: SelectionRange): boolean {
  const bounds = normalizeBounds(range);
  return (
    coord.row >= bounds.topLeft.row
    && coord.row <= bounds.bottomRight.row
    && coord.col >= bounds.topLeft.col
    && coord.col <= bounds.bottomRight.col
  );
}

function escapeRegExpLiteral(value: string): string {
  return value.replace(/[\\^$.*+?()[\]{}|]/g, "\\$&");
}

function createFindPattern(
  query: string,
  matchCase: boolean,
  matchEntireCell: boolean,
  global = false,
): RegExp | null {
  if (query === "") return null;

  let source = "";
  for (let index = 0; index < query.length; index += 1) {
    const char = query[index]!;
    if (char === "~") {
      const next = query[index + 1];
      if (next === "?" || next === "*" || next === "~") {
        source += escapeRegExpLiteral(next);
        index += 1;
      } else {
        source += escapeRegExpLiteral(char);
      }
      continue;
    }

    if (char === "?") {
      source += "[\\s\\S]";
      continue;
    }

    if (char === "*") {
      source += "[\\s\\S]*";
      continue;
    }

    source += escapeRegExpLiteral(char);
  }

  return new RegExp(matchEntireCell ? `^${source}$` : source, `${global ? "g" : ""}${matchCase ? "u" : "iu"}`);
}

function findQueryCanMatchEmpty(query: string): boolean {
  if (query === "") return true;

  for (let index = 0; index < query.length; index += 1) {
    const char = query[index]!;
    if (char === "~") {
      const next = query[index + 1];
      if (next === "?" || next === "*" || next === "~") {
        return false;
      }
      return false;
    }

    if (char === "*") continue;
    return false;
  }

  return true;
}

export interface SpreadsheetReplaceTextOptions {
  matchCase?: boolean;
  matchEntireCell?: boolean;
  replaceAllOccurrences?: boolean;
}

export interface SpreadsheetReplaceTextResult {
  text: string;
  count: number;
}

export function replaceSpreadsheetFindText(
  text: string,
  query: string,
  replacement: string,
  options: SpreadsheetReplaceTextOptions = {},
): SpreadsheetReplaceTextResult | null {
  const pattern = createFindPattern(
    query,
    options.matchCase ?? false,
    options.matchEntireCell ?? false,
    (options.replaceAllOccurrences ?? false) && !findQueryCanMatchEmpty(query),
  );
  if (!pattern) return null;

  let count = 0;
  const nextText = text.replace(pattern, () => {
    count += 1;
    return replacement;
  });
  if (count === 0) return null;

  return {
    text: nextText,
    count: nextText === text ? 0 : count,
  };
}

function getSearchText(
  cell: CellData,
  lookIn: SpreadsheetFindLookIn,
  runtime: FindRuntimeOptions,
): string {
  if (lookIn === "values") {
    return formatCellDisplayValue(
      cell,
      runtime.locale,
      runtime.dateOrderPreference,
      runtime.decimalSeparator,
      runtime.thousandsSeparator,
      runtime.functionLanguage,
    );
  }

  return getLocalizedCellEditorInput(
    cell,
    runtime.locale,
    runtime.dateOrderPreference,
    runtime.decimalSeparator,
    runtime.functionLanguage,
    runtime.functionRegistry,
  );
}

function getSheetIds(document: FindDocument, options: SpreadsheetFindOptions): string[] {
  const activeSheetId = options.sheetId ?? document.sheetOrder[0];
  if (options.within === "workbook") {
    return document.sheetOrder.filter((sheetId) => !!document.sheets[sheetId]);
  }
  return activeSheetId && document.sheets[activeSheetId] ? [activeSheetId] : [];
}

function getCandidates(
  document: FindDocument,
  options: SpreadsheetFindOptions,
): FindCandidate[] {
  const sheetIds = getSheetIds(document, options);
  const range = options.within === "workbook" ? undefined : options.range;
  const candidates: FindCandidate[] = [];

  for (const sheetId of sheetIds) {
    const sheet = document.sheets[sheetId];
    if (!sheet) continue;

    for (const [key, cell] of Object.entries(sheet.cells)) {
      const coord = parseKey(key);
      if (
        coord.row < 0
        || coord.row >= document.config.rows
        || coord.col < 0
        || coord.col >= document.config.cols
      ) {
        continue;
      }

      if (range && !isCoordInsideRange(coord, range)) continue;
      candidates.push({ sheet, row: coord.row, col: coord.col, cell });
    }
  }

  return candidates;
}

function compareCandidates(
  a: FindCandidate,
  b: FindCandidate,
  document: FindDocument,
  searchBy: SpreadsheetFindSearchBy,
): number {
  const sheetDelta = document.sheetOrder.indexOf(a.sheet.id) - document.sheetOrder.indexOf(b.sheet.id);
  if (sheetDelta !== 0) return sheetDelta;

  if (searchBy === "columns") {
    return a.col - b.col || a.row - b.row;
  }
  return a.row - b.row || a.col - b.col;
}

function compareMatchToStart(
  match: SpreadsheetFindMatch,
  start: SpreadsheetFindStart,
  document: FindDocument,
  searchBy: SpreadsheetFindSearchBy,
): number {
  const matchSheetIndex = document.sheetOrder.indexOf(match.sheetId);
  const startSheetIndex = document.sheetOrder.indexOf(start.sheetId);
  const sheetDelta = matchSheetIndex - startSheetIndex;
  if (sheetDelta !== 0) return sheetDelta;

  if (searchBy === "columns") {
    return match.col - start.col || match.row - start.row;
  }
  return match.row - start.row || match.col - start.col;
}

function toMatch(candidate: FindCandidate, text: string): SpreadsheetFindMatch {
  const address = coordToLabel({ row: candidate.row, col: candidate.col });
  return {
    sheetId: candidate.sheet.id,
    sheetName: candidate.sheet.name,
    row: candidate.row,
    col: candidate.col,
    address,
    label: `${quoteSheetNameIfNeeded(candidate.sheet.name)}!${address}`,
    text,
    input: candidate.cell.input,
  };
}

export function findSpreadsheetCells(
  document: FindDocument,
  options: SpreadsheetFindOptions,
  runtime: FindRuntimeOptions,
): SpreadsheetFindMatch[] {
  const pattern = createFindPattern(
    options.query,
    options.matchCase ?? false,
    options.matchEntireCell ?? false,
  );
  if (!pattern) return [];

  const lookIn = options.lookIn ?? "formulas";
  const searchBy = options.searchBy ?? "rows";
  return getCandidates(document, options)
    .sort((a, b) => compareCandidates(a, b, document, searchBy))
    .flatMap((candidate) => {
      const text = getSearchText(candidate.cell, lookIn, runtime);
      return pattern.test(text) ? [toMatch(candidate, text)] : [];
    });
}

export function findNextSpreadsheetCell(
  document: FindDocument,
  options: SpreadsheetFindOptions,
  runtime: FindRuntimeOptions,
): SpreadsheetFindNextResult {
  if (options.query === "") return { ok: false, code: "empty" };

  const matches = findSpreadsheetCells(document, options, runtime);
  if (matches.length === 0) return { ok: false, code: "noMatch" };

  const startAfter = options.startAfter;
  const searchBy = options.searchBy ?? "rows";
  if (!startAfter || getSheetIds(document, options).indexOf(startAfter.sheetId) === -1) {
    return { ok: true, match: matches[0]! };
  }

  return {
    ok: true,
    match: matches.find((match) => (
      compareMatchToStart(match, startAfter, document, searchBy) > 0
    )) ?? matches[0]!,
  };
}
