import { decodeStructuredReferenceColumn, encodeStructuredReferenceColumn, isStructuredReferenceEscape } from "@msheet/formula/structured-reference-syntax";
import { colToLetter, letterToCol, isCellCoordinate, MAX_COLS, MAX_ROWS } from "@msheet/core/cell-address";
import { ErrorType } from "@msheet/core/errors";
import {doBoundsIntersect, isBoundsContained, normalizeBounds} from "@msheet/core/bounds";
import type { CellCoord } from "@msheet/core/types";
import type {
  StructuredReferenceArea,
  StructuredReferenceNode,
} from "@msheet/formula/ast";
import { tokenize } from "@msheet/formula/tokenizer";
import { parseAxisRange } from "@msheet/formula/parser";
import { TokenType } from "@msheet/formula/tokens";
import { getFormulaInputParts } from "./input";
import { serializeSheetName } from "./sheet-names";
import type { FormulaReferenceLabelContext } from "./reference-editing";

const CELL_REF_RE = /^(\$?)([A-Z]+)(\$?)(\d+)$/i;

interface ParsedCellRefToken {
  absCol: boolean;
  col: number;
  absRow: boolean;
  row: number;
}

export interface MoveFormulaReferenceOptions {
  sourceSheetName: string;
  targetSheetName: string;
  referenceHostSheetName: string;
  outputHostSheetName: string;
  sourceStart: CellCoord;
  sourceEnd: CellCoord;
  targetStart: CellCoord;
}

export interface FormulaCoordinateRewriteOptions {
  readonly hostSheetName: string;
  /** Null visits every sheet, for syntax analysis with an identity mapper. */
  readonly targetSheetName: string | null;
  /** Analysis-only visitor: mixed-sheet ranges cannot be rewritten as one
   * rectangle, but each endpoint still contributes copy-relative boundaries. */
  readonly visitMixedSheetEndpoint?: (point: Readonly<CellCoord>, flags: {
    readonly sheetName: string; readonly absRow: boolean; readonly absCol: boolean;
  }) => void;
  /** Return null when every referenced cell was removed. Anchoring flags and
   * qualification are syntax owned by this module, not by the coordinate map. */
  readonly mapRange: (start: Readonly<CellCoord>, end: Readonly<CellCoord>, anchors: {
    readonly sheetName: string;
    readonly start: {readonly absRow: boolean; readonly absCol: boolean};
    readonly end: {readonly absRow: boolean; readonly absCol: boolean};
    /** A:A spans every row. Only result columns are used: rows stay whole. */
    readonly wholeColumns?: boolean;
    /** 1:1 spans every column. Only result rows are used: columns stay whole. */
    readonly wholeRows?: boolean;
  }) =>
    {readonly start: Readonly<CellCoord>; readonly end: Readonly<CellCoord>}
    | {readonly areas: readonly {readonly start: Readonly<CellCoord>; readonly end: Readonly<CellCoord>}[]}
    | null;
}

/** Rewrite structural coordinates without copy-relative semantics. Preserve
 * untouched syntax, including repeated qualifiers, spacing and absolute flags.
 * Preserve mixed-sheet ranges as a unit; reject unproven dynamic ranges rather
 * than editing one endpoint. */
export function rewriteFormulaReferenceCoordinates(input: string, options: FormulaCoordinateRewriteOptions): string {
  const formula = getFormulaInputParts(input);
  if (!formula) return input;
  const body = formula.expression;
  let tokens;
  try { tokens = tokenize(body, {decimalSeparator: "."}); } catch { return input; }
  const edits: {start: number; end: number; text: string}[] = [];
  const applies = (sheet: string) => options.targetSheetName === null || areSameSheetNames(sheet, options.targetSheetName);
  const rewrite = (first: FormulaToken, last: FormulaToken, owner: FormulaToken, sheetName: string) => {
    const a = parseCellRefToken(first.value), b = parseCellRefToken(last.value);
    if (!a || !b) return;
    // An already-invalid reference stays broken; unrelated structural edits must
    // not repair it or reject the workbook (including unselected lazy branches).
    if (!isCellCoordinate(a.row, a.col) || !isCellCoordinate(b.row, b.col)) return;
    const mapped = options.mapRange(Object.freeze({row: a.row, col: a.col}), Object.freeze({row: b.row, col: b.col}),
      Object.freeze({sheetName, start: Object.freeze({absRow: a.absRow, absCol: a.absCol}), end: Object.freeze({absRow: b.absRow, absCol: b.absCol})}));
    const areas = mapped && "areas" in mapped ? mapped.areas : undefined;
    const result = mapped && "areas" in mapped ? mapped.areas.length === 1 ? mapped.areas[0] : null : mapped;
    if (areas && areas.length > 1) {
      if (first === last) throw new TypeError("A single reference cannot become a union.");
      const qualifier = owner === first ? "" : `${serializeSheetName(sheetName)}!`;
      for (const area of areas) for (const coord of [area.start, area.end])
        if (!coord || ![coord.row, coord.col].every(n => Number.isSafeInteger(n) && n >= 0 && n < Number.MAX_SAFE_INTEGER)) throw new TypeError("Invalid rewritten formula coordinate.");
      if (areas.some(area => !isCellCoordinate(area.start.row, area.start.col) || !isCellCoordinate(area.end.row, area.end.col))) {
        edits.push({start: owner.position, end: last.position + last.value.length, text: ErrorType.REF});
        return;
      }
      const parts = areas.map(area => {
        const start = formatCellRefToken({...a, ...area.start}), end = formatCellRefToken({...b, ...area.end});
        return qualifier + (start === end ? start : `${start}:${end}`);
      });
      // Parentheses preserve a single reference argument in function calls.
      edits.push({start: owner.position, end: last.position + last.value.length, text: `(${parts.join(",")})`});
      return;
    }
    if (result === null) {
      edits.push({start: owner.position, end: last.position + last.value.length, text: ErrorType.REF});
      return;
    }
    for (const coord of [result.start, result.end]) if (!coord || ![coord.row, coord.col].every(n => Number.isSafeInteger(n) && n >= 0 && n < Number.MAX_SAFE_INTEGER))
      throw new TypeError("Invalid rewritten formula coordinate.");
    if (!isCellCoordinate(result.start.row, result.start.col) || !isCellCoordinate(result.end.row, result.end.col)) {
      edits.push({start: owner.position, end: last.position + last.value.length, text: ErrorType.REF});
      return;
    }
    if (first === last && (result.start.row !== result.end.row || result.start.col !== result.end.col))
      throw new TypeError("A single reference cannot become a range.");
    const endpoints = first === last ? [[first, a, result.start] as const]
      : [[first, a, result.start] as const, [last, b, result.end] as const];
    for (const [token, ref, coord] of endpoints) {
      if (ref.row === coord.row && ref.col === coord.col) continue;
      edits.push({start: token.position, end: token.position + token.value.length, text: formatCellRefToken({...ref, row: coord.row, col: coord.col})});
    }
  };
  const rewriteAxis = (axisToken: FormulaToken, ref: ParsedAxisRangeToken, owner: FormulaToken, sheetName: string) => {
    const rows = ref.axis === "row", whole = rows ? MAX_COLS - 1 : MAX_ROWS - 1;
    const point = (index: number, other: number) => Object.freeze(rows ? {row: index, col: other} : {row: other, col: index});
    const anchor = (absolute: boolean) => Object.freeze(rows ? {absRow: absolute, absCol: true} : {absRow: true, absCol: absolute});
    const mapped = options.mapRange(point(ref.start, 0), point(ref.end, whole),
      Object.freeze({sheetName, start: anchor(ref.absStart), end: anchor(ref.absEnd), ...(rows ? {wholeRows: true} : {wholeColumns: true})}));
    if (mapped && "areas" in mapped && mapped.areas.length > 1) throw new TypeError("Cannot structurally rewrite a whole-axis reference into a union.");
    const result = mapped && "areas" in mapped ? mapped.areas[0] ?? null : mapped;
    const [start, end] = result ? [result.start, result.end].map(coord => rows ? coord.row : coord.col) : [];
    if (result && ![start, end].every(index => Number.isSafeInteger(index) && index >= 0 && index < Number.MAX_SAFE_INTEGER))
      throw new TypeError("Invalid rewritten formula coordinate.");
    const limit = rows ? MAX_ROWS : MAX_COLS;
    const text = result === null || start >= limit || end >= limit ? ErrorType.REF : formatAxisRangeToken({...ref, start, end});
    if (text === ErrorType.REF) edits.push({start: owner.position, end: axisToken.position + axisToken.value.length, text});
    else if (text !== axisToken.value) edits.push({start: axisToken.position, end: axisToken.position + axisToken.value.length, text});
  };
  for (let i = 0; i < tokens.length; i++) {
    const token = tokens[i];
    const axis = axisRangeAt(tokens, i);
    if (axis) {
      const sheet = axis.sheet ?? options.hostSheetName;
      if (applies(sheet)) {
        if (tokens[i - 1]?.type === TokenType.Colon || tokens[axis.last + 1]?.type === TokenType.Colon)
          throw new TypeError("Cannot structurally rewrite an unproven reference range.");
        rewriteAxis(axis.token, axis.ref, token, sheet);
      }
      i = axis.last;
      continue;
    }
    const repeated = parseRepeatedQualifiedReferenceRange(tokens, i, options.hostSheetName);
    if (repeated) {
      // A mixed-sheet pair is not one rectangular worksheet reference. Keep
      // the entire expression intact, including both qualifiers, so unrelated
      // structural edits can still proceed without inventing a target sheet.
      if (areSameSheetNames(repeated.startSheetName, repeated.endSheetName) && applies(repeated.startSheetName)) {
        rewrite(tokens[token.type === TokenType.Identifier ? i + 2 : i], repeated.endToken, token, repeated.startSheetName);
      } else if (!areSameSheetNames(repeated.startSheetName, repeated.endSheetName) && options.visitMixedSheetEndpoint) {
        const first = tokens[token.type === TokenType.Identifier ? i + 2 : i];
        for (const [endpoint, sheetName] of [[first, repeated.startSheetName], [repeated.endToken, repeated.endSheetName]] as const) {
          const ref = parseCellRefToken(endpoint.value);
          if (ref && isCellCoordinate(ref.row, ref.col)) options.visitMixedSheetEndpoint(
            {row: ref.row, col: ref.col}, {sheetName, absRow: ref.absRow, absCol: ref.absCol});
        }
      }
      i = repeated.endTokenIndex;
      continue;
    }
    const qualified = token.type === TokenType.Identifier && tokens[i + 1]?.type === TokenType.Exclamation
      && tokens[i + 2]?.type === TokenType.CellRef;
    if (!qualified && token.type !== TokenType.CellRef) continue;
    const firstIndex = qualified ? i + 2 : i;
    const sheet = qualified ? token.value : options.hostSheetName;
    const range = tokens[firstIndex + 1]?.type === TokenType.Colon && tokens[firstIndex + 2]?.type === TokenType.CellRef;
    if (applies(sheet)) {
      if (tokens[firstIndex - 1]?.type === TokenType.Colon || tokens[firstIndex + (range ? 3 : 1)]?.type === TokenType.Colon)
        throw new TypeError("Cannot structurally rewrite an unproven reference range.");
      rewrite(tokens[firstIndex], tokens[range ? firstIndex + 2 : firstIndex], token, sheet);
    }
    i = range ? firstIndex + 2 : firstIndex;
  }
  if (!edits.length) return input;
  let result = input.slice(0, formula.prefixIndex + 1), cursor = 0;
  for (const edit of edits) {
    result += body.slice(cursor, edit.start) + edit.text;
    cursor = edit.end;
  }
  return result + body.slice(cursor);
}

function parseCellRefToken(token: string): ParsedCellRefToken | null {
  const match = token.match(CELL_REF_RE);
  if (!match) return null;

  return {
    absCol: match[1] === "$",
    col: letterToCol(match[2].toUpperCase()),
    absRow: match[3] === "$",
    row: parseInt(match[4], 10) - 1,
  };
}

interface ParsedAxisRangeToken {axis: "row" | "col"; absStart: boolean; start: number; absEnd: boolean; end: number}
/** A whole-column (A:A) or whole-row (1:1) token at `index`, optionally `Sheet!`-qualified. */
function axisRangeAt(tokens: readonly FormulaToken[], index: number) {
  const qualified = tokens[index].type === TokenType.Identifier && tokens[index + 1]?.type === TokenType.Exclamation;
  const token = tokens[qualified ? index + 2 : index];
  if (token?.type !== TokenType.ColumnRange && token?.type !== TokenType.RowRange) return null;
  const range = parseAxisRange(token.value), axis = token.type === TokenType.RowRange ? "row" : "col";
  const ref: ParsedAxisRangeToken = {axis, absStart: range.start[axis === "row" ? "absRow" : "absCol"], start: range.start[axis],
    absEnd: range.end[axis === "row" ? "absRow" : "absCol"], end: range.end[axis]};
  return {token, ref, last: qualified ? index + 2 : index, sheet: qualified ? tokens[index].value : undefined};
}
function formatAxisRangeToken(ref: ParsedAxisRangeToken): string {
  const label = (index: number) => ref.axis === "row" ? String(index + 1) : colToLetter(index);
  return `${ref.absStart ? "$" : ""}${label(ref.start)}:${ref.absEnd ? "$" : ""}${label(ref.end)}`;
}

/** Build a whole-axis reference without defined-name or table substitution. Indices are zero-based. */
export function buildFormulaAxisReferenceLabel(
  range: {readonly axis: "rows" | "columns"; readonly start: number; readonly end: number; readonly absolute: boolean},
  refSheetId: string,
  context: FormulaReferenceLabelContext,
): string {
  const label = formatAxisRangeToken({axis: range.axis === "rows" ? "row" : "col", start: range.start, end: range.end,
    absStart: range.absolute, absEnd: range.absolute});
  const sheet = context.sheets[refSheetId];
  return context.editingSheetId && refSheetId !== context.editingSheetId && sheet
    ? `${serializeSheetName(sheet.name)}!${label}` : label;
}

function formatCellRefToken(ref: ParsedCellRefToken): string {
  return `${ref.absCol ? "$" : ""}${colToLetter(ref.col)}${ref.absRow ? "$" : ""}${ref.row + 1}`;
}

function shiftCellRefToken(
  token: string,
  rowOffset: number,
  colOffset: number,
): { value: string; valid: boolean } {
  const ref = parseCellRefToken(token);
  if (!ref) return { value: token, valid: true };

  const nextCol = ref.absCol ? ref.col : ref.col + colOffset;
  const nextRow = ref.absRow ? ref.row : ref.row + rowOffset;

  if (!isCellCoordinate(ref.row, ref.col) || !isCellCoordinate(nextRow, nextCol)) {
    return { value: ErrorType.REF, valid: false };
  }

  return {
    value: formatCellRefToken({
      ...ref,
      col: nextCol,
      row: nextRow,
    }),
    valid: true,
  };
}

/** Translate references in canonical authored formula text. Display-locale
 * input must be canonicalized before applying durable reference transforms. */
export function translateFormulaReferences(
  input: string,
  rowOffset: number,
  colOffset: number,
): string {
  if (rowOffset === 0 && colOffset === 0) return input;

  const formula = getFormulaInputParts(input);
  if (!formula) return input;

  const prefix = input.slice(0, formula.prefixIndex + 1);
  const body = formula.expression;

  let tokens;
  try {
    tokens = tokenize(body, {decimalSeparator: "."});
  } catch {
    return input;
  }

  let cursor = 0;
  let changed = false;
  let result = "";

  for (let i = 0; i < tokens.length; i++) {
    const token = tokens[i];

    const axis = axisRangeAt(tokens, i);
    if (axis) {
      const {token: axisToken, ref} = axis;
      const offset = ref.axis === "row" ? rowOffset : colOffset, limit = ref.axis === "row" ? MAX_ROWS : MAX_COLS;
      const start = ref.absStart ? ref.start : ref.start + offset, end = ref.absEnd ? ref.end : ref.end + offset;
      const valid = [start, end].every(index => index >= 0 && index < limit);
      const next = valid ? formatAxisRangeToken({...ref, start, end}) : ErrorType.REF;
      result += body.slice(cursor, valid ? axisToken.position : token.position) + next;
      cursor = axisToken.position + axisToken.value.length;
      changed ||= next !== axisToken.value;
      i = axis.last;
      continue;
    }

    if (
      token.type === TokenType.Identifier &&
      tokens[i + 1]?.type === TokenType.Exclamation &&
      tokens[i + 2]?.type === TokenType.CellRef
    ) {
      const firstRef = tokens[i + 2];
      const isRange =
        tokens[i + 3]?.type === TokenType.Colon &&
        tokens[i + 4]?.type === TokenType.CellRef;

      if (isRange) {
        const secondRef = tokens[i + 4];
        const nextFirst = shiftCellRefToken(firstRef.value, rowOffset, colOffset);
        const nextSecond = shiftCellRefToken(secondRef.value, rowOffset, colOffset);

        if (!nextFirst.valid || !nextSecond.valid) {
          result += body.slice(cursor, token.position);
          result += ErrorType.REF;
          cursor = secondRef.position + secondRef.value.length;
          changed = true;
        } else {
          result += body.slice(cursor, firstRef.position);
          result += nextFirst.value;
          cursor = firstRef.position + firstRef.value.length;
          result += body.slice(cursor, secondRef.position);
          result += nextSecond.value;
          cursor = secondRef.position + secondRef.value.length;
          changed ||= nextFirst.value !== firstRef.value || nextSecond.value !== secondRef.value;
        }
        i += 4;
        continue;
      }

      const nextRef = shiftCellRefToken(firstRef.value, rowOffset, colOffset);
      result += body.slice(cursor, token.position);
      result += nextRef.valid ? body.slice(token.position, firstRef.position) + nextRef.value : ErrorType.REF;
      cursor = firstRef.position + firstRef.value.length;
      changed ||= !nextRef.valid || nextRef.value !== firstRef.value;
      i += 2;
      continue;
    }

    if (token.type !== TokenType.CellRef) continue;

    const isRange =
      tokens[i + 1]?.type === TokenType.Colon &&
      tokens[i + 2]?.type === TokenType.CellRef;

    if (isRange) {
      const secondRef = tokens[i + 2];
      const nextFirst = shiftCellRefToken(token.value, rowOffset, colOffset);
      const nextSecond = shiftCellRefToken(secondRef.value, rowOffset, colOffset);

      if (!nextFirst.valid || !nextSecond.valid) {
        result += body.slice(cursor, token.position);
        result += ErrorType.REF;
        cursor = secondRef.position + secondRef.value.length;
        changed = true;
      } else {
        result += body.slice(cursor, token.position);
        result += nextFirst.value;
        cursor = token.position + token.value.length;
        result += body.slice(cursor, secondRef.position);
        result += nextSecond.value;
        cursor = secondRef.position + secondRef.value.length;
        changed ||= nextFirst.value !== token.value || nextSecond.value !== secondRef.value;
      }
      i += 2;
      continue;
    }

    result += body.slice(cursor, token.position);
    const nextRef = shiftCellRefToken(token.value, rowOffset, colOffset);
    result += nextRef.value;
    cursor = token.position + token.value.length;
    changed ||= !nextRef.valid || nextRef.value !== token.value;
  }

  if (!changed) return input;

  result += body.slice(cursor);
  return `${prefix}${result}`;
}

export function qualifyUnqualifiedFormulaReferences(
  input: string,
  sheetName: string,
): string {
  const formula = getFormulaInputParts(input);
  if (!formula) return input;

  const prefix = input.slice(0, formula.prefixIndex + 1);
  const body = formula.expression;
  const qualifier = `${serializeSheetName(sheetName)}!`;

  let tokens;
  try {
    tokens = tokenize(body, { decimalSeparator: "." });
  } catch {
    return input;
  }

  let cursor = 0;
  let changed = false;
  let result = "";

  for (let i = 0; i < tokens.length; i += 1) {
    const token = tokens[i];
    if (token.type === TokenType.EOF) break;
    if (token.type !== TokenType.CellRef) continue;
    if (tokens[i - 1]?.type === TokenType.Exclamation) continue;
    if (
      tokens[i - 1]?.type === TokenType.Colon
      && tokens[i - 2]?.type === TokenType.CellRef
      && tokens[i - 3]?.type === TokenType.Exclamation
    ) {
      continue;
    }

    const isRange =
      tokens[i + 1]?.type === TokenType.Colon
      && tokens[i + 2]?.type === TokenType.CellRef;

    result += body.slice(cursor, token.position);
    result += qualifier;
    result += token.value;
    cursor = token.position + token.value.length;
    changed = true;

    if (isRange) {
      const secondRef = tokens[i + 2]!;
      result += body.slice(cursor, secondRef.position);
      result += secondRef.value;
      cursor = secondRef.position + secondRef.value.length;
      i += 2;
    }
  }

  if (!changed) return input;

  result += body.slice(cursor);
  return `${prefix}${result}`;
}

function normalizeTableReferenceName(name: string): string {
  return name.trim().toUpperCase();
}

export function renameTableRefsInFormula(
  input: string,
  oldName: string,
  newName: string,
): string {
  const formula = getFormulaInputParts(input);
  if (!formula) return input;

  const body = formula.expression;
  let tokens;
  try {
    tokens = tokenize(body, { decimalSeparator: "." });
  } catch {
    return input;
  }

  const oldKey = normalizeTableReferenceName(oldName);
  const prefix = input.slice(0, formula.prefixIndex + 1);
  let cursor = 0;
  let changed = false;
  let result = "";

  for (let i = 0; i < tokens.length - 1; i += 1) {
    const token = tokens[i]!;
    if (
      token.type !== TokenType.Identifier
      || tokens[i + 1]?.type !== TokenType.StructuredReference
      || normalizeTableReferenceName(token.value) !== oldKey
    ) {
      continue;
    }

    result += body.slice(cursor, token.position);
    result += newName;
    cursor = token.position + token.value.length;
    changed = true;
  }

  if (!changed) return input;

  result += body.slice(cursor);
  return `${prefix}${result}`;
}

export interface RenameTableColumnRefsOptions {
  tableName: string;
  oldColumnName: string;
  newColumnName: string;
  includeImplicit?: boolean;
}

export interface RenameTableColumnsRefsOptions {
  tableName: string;
  renames: readonly {oldColumnName: string; newColumnName: string}[];
  includeImplicit?: boolean;
}

export interface InvalidateTableColumnRefsOptions {
  tableName: string;
  columnNames: readonly string[];
  includeImplicit?: boolean;
  /** Invalidates every structured reference when the table itself was removed. */
  invalidateEntireTable?: boolean;
}

function normalizeStructuredReferenceColumnName(name: string): string {
  return name.trim().toUpperCase();
}

function isStructuredReferenceSpecifier(value: string): boolean {
  const specifier = value.trim().replace(/\s+/g, "").toUpperCase();
  return (
    specifier === "#ALL"
    || specifier === "#DATA"
    || specifier === "#HEADERS"
    || specifier === "#TOTALS"
    || specifier === "#THISROW"
  );
}

function renameStructuredReferenceColumnName(
  value: string,
  renames: ReadonlyMap<string, string>,
): { value: string; changed: boolean } {
  if (isStructuredReferenceSpecifier(value)) {
    return { value, changed: false };
  }

  const newColumnName = renames.get(normalizeStructuredReferenceColumnName(decodeStructuredReferenceColumn(value)));
  if (newColumnName === undefined) {
    return { value, changed: false };
  }

  return { value: encodeStructuredReferenceColumn(newColumnName), changed: true };
}

function renameCurrentRowStructuredReference(
  value: string,
  renames: ReadonlyMap<string, string>,
): { value: string; changed: boolean } {
  const trimmed = value.trim();
  if (!trimmed.startsWith("@")) {
    return renameStructuredReferenceColumnName(value, renames);
  }

  const rest = trimmed.slice(1).trim();
  if (rest.startsWith("[") && rest.endsWith("]")) {
    const column = rest.slice(1, -1);
    const renamed = renameStructuredReferenceColumnName(column, renames);
    return renamed.changed
      ? { value: `@[${renamed.value}]`, changed: true }
      : { value, changed: false };
  }

  const renamed = renameStructuredReferenceColumnName(rest, renames);
  return renamed.changed
    ? { value: `@${renamed.value}`, changed: true }
    : { value, changed: false };
}

function splitStructuredReferenceItems(
  body: string,
): { items: string[]; separators: string[] } | null {
  let index = 0;
  const items: string[] = [];
  const separators: string[] = [];

  function skipSpaces(): void {
    while (index < body.length && /\s/.test(body[index])) index += 1;
  }

  skipSpaces();
  if (body[index] !== "[") return null;

  while (index < body.length) {
    skipSpaces();
    if (body[index] !== "[") return null;
    index += 1;

    const start = index;
    while (index < body.length && body[index] !== "]") index += isStructuredReferenceEscape(body, index) ? 2 : 1;
    if (index >= body.length) return null;

    items.push(body.slice(start, index));
    index += 1;
    skipSpaces();

    if (index >= body.length) break;
    if (body[index] !== "," && body[index] !== ":") return null;
    separators.push(body[index]);
    index += 1;
  }

  return { items, separators };
}

function parseStructuredReferenceArea(value: string): StructuredReferenceArea | null {
  const specifier = value.trim().replace(/\s+/g, "").toUpperCase();
  switch (specifier) {
    case "#ALL": return "all";
    case "#DATA": return "data";
    case "#HEADERS": return "headers";
    case "#TOTALS": return "totals";
    case "#THISROW": return "thisRow";
    default: return null;
  }
}

function parseCurrentRowStructuredReference(value: string): {
  area: StructuredReferenceArea;
  columns: string[];
} | null {
  const trimmed = value.trim();
  if (!trimmed.startsWith("@")) return null;

  const rest = trimmed.slice(1).trim();
  if (rest === "") return { area: "thisRow", columns: [] };
  if (rest.startsWith("[") && rest.endsWith("]")) {
    const items = splitStructuredReferenceItems(rest);
    return items ? { area: "thisRow", columns: items.items.map(item => decodeStructuredReferenceColumn(item.trim())) } : null;
  }
  return { area: "thisRow", columns: [decodeStructuredReferenceColumn(rest)] };
}

function parseStructuredReferenceTokenValue(value: string): {
  area?: StructuredReferenceArea;
  columns: string[];
} | null {
  if (!value.startsWith("[") || !value.endsWith("]")) return null;
  const body = value.slice(1, -1).trim();
  if (body === "") return null;

  const currentRow = parseCurrentRowStructuredReference(body);
  if (currentRow) return currentRow;

  const items = splitStructuredReferenceItems(body)?.items ?? [body];
  let area: StructuredReferenceArea | undefined;
  const columns: string[] = [];
  for (const item of items) {
    const trimmed = item.trim();
    if (trimmed === "") continue;
    const currentRowItem = parseCurrentRowStructuredReference(trimmed);
    if (currentRowItem) {
      area = currentRowItem.area;
      columns.push(...currentRowItem.columns);
      continue;
    }
    const parsedArea = parseStructuredReferenceArea(trimmed);
    if (parsedArea) {
      area = parsedArea;
      continue;
    }
    columns.push(decodeStructuredReferenceColumn(trimmed));
  }
  return area ? { area, columns } : { columns };
}

export interface StructuredReferenceOccurrence {
  /** Whether the occurrence names its table or resolves from its Workbook owner. */
  mode: "explicit" | "implicit";
  /** Input-relative span covering the complete occurrence, including an explicit table name. */
  span: { start: number; end: number };
  /** Parsed, context-free structured-reference syntax. */
  reference: StructuredReferenceNode;
}

/**
 * Scans a formula once and returns every parsed structured-reference occurrence.
 * Workbook context is intentionally absent; callers decide how implicit references resolve.
 */
export function getStructuredReferenceOccurrences(
  input: string,
): StructuredReferenceOccurrence[] {
  const formula = getFormulaInputParts(input);
  if (!formula) return [];

  let tokens;
  try {
    tokens = tokenize(formula.expression, { decimalSeparator: "." });
  } catch {
    return [];
  }

  const inputOffset = formula.prefixIndex + 1;
  const occurrences: StructuredReferenceOccurrence[] = [];
  for (let index = 0; index < tokens.length; index += 1) {
    const token = tokens[index]!;
    if (token.type === TokenType.EOF) break;

    if (
      token.type === TokenType.Identifier
      && tokens[index + 1]?.type === TokenType.StructuredReference
    ) {
      const structuredToken = tokens[index + 1]!;
      const parsed = parseStructuredReferenceTokenValue(structuredToken.value);
      if (parsed) {
        const start = inputOffset + token.position;
        const end = inputOffset + structuredToken.position + structuredToken.value.length;
        occurrences.push({
          mode: "explicit",
          span: { start, end },
          reference: {
            type: "structuredReference",
            tableName: token.value,
            ...parsed,
            span: { start, end },
          },
        });
      }
      index += 1;
      continue;
    }

    if (
      token.type !== TokenType.StructuredReference
      || tokens[index - 1]?.type === TokenType.Identifier
    ) {
      continue;
    }

    const parsed = parseStructuredReferenceTokenValue(token.value);
    if (!parsed) continue;
    const start = inputOffset + token.position;
    const end = start + token.value.length;
    occurrences.push({
      mode: "implicit",
      span: { start, end },
      reference: {
        type: "structuredReference",
        ...parsed,
        span: { start, end },
      },
    });
  }
  return occurrences;
}

/** Applies zero or more replacements to occurrences returned by one scan. */
export function replaceStructuredReferenceOccurrences(
  input: string,
  occurrences: readonly StructuredReferenceOccurrence[],
  getReplacement: (occurrence: StructuredReferenceOccurrence) => string | undefined,
): string {
  let cursor = 0;
  let changed = false;
  let result = "";
  for (const occurrence of occurrences) {
    const replacement = getReplacement(occurrence);
    if (replacement === undefined) continue;
    result += input.slice(cursor, occurrence.span.start);
    result += replacement;
    cursor = occurrence.span.end;
    changed = true;
  }
  if (!changed) return input;
  result += input.slice(cursor);
  return result;
}

function renameStructuredReferenceTokenValue(
  value: string,
  renames: ReadonlyMap<string, string>,
): string {
  if (!value.startsWith("[") || !value.endsWith("]")) return value;

  const body = value.slice(1, -1);
  const itemList = splitStructuredReferenceItems(body);

  if (itemList) {
    let changed = false;
    const renamedItems = itemList.items.map((item) => {
      const renamed = renameCurrentRowStructuredReference(item, renames);
      changed ||= renamed.changed;
      return renamed.value;
    });
    if (!changed) return value;

    const rewritten = renamedItems.map((item, index) => {
      const separator = itemList.separators[index] ?? "";
      return `[${item}]${separator}`;
    }).join("");
    return `[${rewritten}]`;
  }

  const renamed = renameCurrentRowStructuredReference(body, renames);
  return renamed.changed ? `[${renamed.value}]` : value;
}

export function renameTableColumnRefsInFormula(
  input: string,
  options: RenameTableColumnRefsOptions,
): string {
  return renameTableColumnsRefsInFormula(input, {...options, renames: [{oldColumnName: options.oldColumnName, newColumnName: options.newColumnName}]});
}

/** Every reference is mapped from its original spelling exactly once. Header
 * swaps and rename chains must not cascade through intermediate names. */
export function renameTableColumnsRefsInFormula(
  input: string,
  options: RenameTableColumnsRefsOptions,
): string {
  const renames = new Map<string, string>();
  for (const rename of options.renames) {
    const key = normalizeStructuredReferenceColumnName(rename.oldColumnName);
    if (renames.has(key) && renames.get(key) !== rename.newColumnName) throw new TypeError("Conflicting column renames.");
    renames.set(key, rename.newColumnName);
  }
  if (!renames.size) return input;
  const formula = getFormulaInputParts(input);
  if (!formula) return input;

  const body = formula.expression;
  let tokens;
  try {
    tokens = tokenize(body, { decimalSeparator: "." });
  } catch {
    return input;
  }

  const tableKey = normalizeTableReferenceName(options.tableName);
  const prefix = input.slice(0, formula.prefixIndex + 1);
  let cursor = 0;
  let changed = false;
  let result = "";

  for (let i = 0; i < tokens.length; i += 1) {
    const token = tokens[i]!;
    if (token.type === TokenType.EOF) break;

    if (
      token.type === TokenType.Identifier
      && tokens[i + 1]?.type === TokenType.StructuredReference
      && normalizeTableReferenceName(token.value) === tableKey
    ) {
      const structuredRef = tokens[i + 1]!;
      const replacement = renameStructuredReferenceTokenValue(
        structuredRef.value,
        renames,
      );
      if (replacement !== structuredRef.value) {
        result += body.slice(cursor, structuredRef.position);
        result += replacement;
        cursor = structuredRef.position + structuredRef.value.length;
        changed = true;
      }
      i += 1;
      continue;
    }

    if (
      !options.includeImplicit
      || token.type !== TokenType.StructuredReference
      || tokens[i - 1]?.type === TokenType.Identifier
    ) {
      continue;
    }

    const replacement = renameStructuredReferenceTokenValue(
      token.value,
      renames,
    );
    if (replacement !== token.value) {
      result += body.slice(cursor, token.position);
      result += replacement;
      cursor = token.position + token.value.length;
      changed = true;
    }
  }

  if (!changed) return input;

  result += body.slice(cursor);
  return `${prefix}${result}`;
}

export function invalidateTableColumnRefsInFormula(
  input: string,
  options: InvalidateTableColumnRefsOptions,
): string {
  if (options.columnNames.length === 0 && !options.invalidateEntireTable) return input;

  const columnKeys = new Set(
    options.columnNames.map((name) => normalizeStructuredReferenceColumnName(name)),
  );
  const tableKey = normalizeTableReferenceName(options.tableName);
  const occurrences = getStructuredReferenceOccurrences(input);
  return replaceStructuredReferenceOccurrences(input, occurrences, (occurrence) => {
    const applies = occurrence.mode === "explicit"
      ? normalizeTableReferenceName(occurrence.reference.tableName ?? "") === tableKey
      : options.includeImplicit === true;
    if (!applies) return undefined;
    if (options.invalidateEntireTable) return ErrorType.REF;
    return occurrence.reference.columns.some((columnName) => (
      columnKeys.has(normalizeStructuredReferenceColumnName(columnName))
    ))
      ? ErrorType.REF
      : undefined;
  });
}

function isRefInsideMoveSource(
  ref: ParsedCellRefToken,
  options: MoveFormulaReferenceOptions,
): boolean {
  const top = Math.min(options.sourceStart.row, options.sourceEnd.row);
  const bottom = Math.max(options.sourceStart.row, options.sourceEnd.row);
  const left = Math.min(options.sourceStart.col, options.sourceEnd.col);
  const right = Math.max(options.sourceStart.col, options.sourceEnd.col);

  return (
    ref.row >= top
    && ref.row <= bottom
    && ref.col >= left
    && ref.col <= right
  );
}

function moveRefIntoTarget(
  ref: ParsedCellRefToken,
  options: MoveFormulaReferenceOptions,
): ParsedCellRefToken {
  return {
    ...ref,
    row: options.targetStart.row + (ref.row - options.sourceStart.row),
    col: options.targetStart.col + (ref.col - options.sourceStart.col),
  };
}

function formatQualifiedRef(
  ref: ParsedCellRefToken,
  sheetName: string,
  outputHostSheetName: string,
): string {
  const label = formatCellRefToken(ref);
  return areSameSheetNames(sheetName, outputHostSheetName)
    ? label
    : `${serializeSheetName(sheetName)}!${label}`;
}

function formatQualifiedRange(
  start: ParsedCellRefToken,
  end: ParsedCellRefToken,
  sheetName: string,
  outputHostSheetName: string,
): string {
  const startLabel = formatCellRefToken(start);
  const endLabel = formatCellRefToken(end);
  return areSameSheetNames(sheetName, outputHostSheetName)
    ? `${startLabel}:${endLabel}`
    : `${serializeSheetName(sheetName)}!${startLabel}:${endLabel}`;
}

/** Source membership wins over overwritten destination membership, including overlaps. */
function moveReferenceBounds(options: MoveFormulaReferenceOptions) {
  const source = normalizeBounds({start: options.sourceStart, end: options.sourceEnd});
  const target = {topLeft: options.targetStart, bottomRight: {
    row: options.targetStart.row + source.bottomRight.row - source.topLeft.row,
    col: options.targetStart.col + source.bottomRight.col - source.topLeft.col}};
  return {source, target};
}

/** Endpoint membership can change at either edge of the source or overwritten
 * target. Keep cut authority beside the rewrite geometry, including whole axes. */
export function moveReferenceCriticalCoordinates(options: MoveFormulaReferenceOptions) {
  const {source, target} = moveReferenceBounds(options);
  const cuts = (axis: "row" | "col") => {
    const s = source.topLeft[axis], e = source.bottomRight[axis], t = target.topLeft[axis], u = target.bottomRight[axis];
    const delta = t - s;
    // Strip shrink is safe only while the translated strip fits its remainder.
    // For a leading strip: end >= T.end and start + delta >= S.end + 1.
    // For a trailing strip: start <= T.start and end + delta <= S.start - 1.
    // Include the equality-to-inequality transitions, not just membership edges.
    return [s, e + 1, t, u + 1, ...(delta > 0 ? [u, e + 1 - delta] : delta < 0 ? [t + 1, s - delta] : [])];
  };
  return {row: cuts("row"), col: cuts("col")};
}

// Excel 16.114 (2026-10-20): nonoverlapping edge cuts shrink the original
// rectangle when the translated strip fits in its remainder. This is not a
// union of moved and fixed cells. Other partial geometry remains unproven.
function projectMovedRange(start: ParsedCellRefToken, end: ParsedCellRefToken, sheet: string,
  options: MoveFormulaReferenceOptions): "unsafe" | "invalid" | {start: ParsedCellRefToken; end: ParsedCellRefToken; sheet: string} | null {
  const {source, target} = moveReferenceBounds(options);
  const reference = normalizeBounds({start, end});
  const fromSource = areSameSheetNames(sheet, options.sourceSheetName);
  const toTarget = areSameSheetNames(sheet, options.targetSheetName);
  const sourceHit = fromSource && doBoundsIntersect(source, reference);
  const targetHit = toTarget && doBoundsIntersect(target, reference);
  if (sourceHit && isBoundsContained(source, reference))
    return {start: moveRefIntoTarget(start, options), end: moveRefIntoTarget(end, options), sheet: options.targetSheetName};
  const sameSheet = areSameSheetNames(options.sourceSheetName, options.targetSheetName);
  if (sameSheet && doBoundsIntersect(source, target)
    && (sourceHit || targetHit && !isBoundsContained(target, reference))) return "unsafe";
  if (targetHit && isBoundsContained(target, reference)) return "invalid";
  if (!sourceHit) return null;
  if (!sameSheet || start.row > end.row || start.col > end.col) return "unsafe";
  const a = {...start}, b = {...end};
  const strip = {topLeft: {row: Math.max(start.row, source.topLeft.row), col: Math.max(start.col, source.topLeft.col)},
    bottomRight: {row: Math.min(end.row, source.bottomRight.row), col: Math.min(end.col, source.bottomRight.col)}};
  if (strip.topLeft.col === start.col && strip.bottomRight.col === end.col && strip.topLeft.row === start.row) a.row = strip.bottomRight.row + 1;
  else if (strip.topLeft.col === start.col && strip.bottomRight.col === end.col && strip.bottomRight.row === end.row) b.row = strip.topLeft.row - 1;
  else if (strip.topLeft.row === start.row && strip.bottomRight.row === end.row && strip.topLeft.col === start.col) a.col = strip.bottomRight.col + 1;
  else if (strip.topLeft.row === start.row && strip.bottomRight.row === end.row && strip.bottomRight.col === end.col) b.col = strip.topLeft.col - 1;
  else return "unsafe";
  const translated = {topLeft: moveRefIntoTarget({...start, ...strip.topLeft}, options),
    bottomRight: moveRefIntoTarget({...end, ...strip.bottomRight}, options)};
  if (!isBoundsContained({topLeft: a, bottomRight: b}, translated)) return "unsafe";
  return {start: a, end: b, sheet};
}

function rewriteMovedSingleRef(
  ref: ParsedCellRefToken,
  effectiveSheetName: string,
  wasQualified: boolean,
  options: MoveFormulaReferenceOptions,
): string | null {
  if (
    areSameSheetNames(effectiveSheetName, options.sourceSheetName)
    && isRefInsideMoveSource(ref, options)
  ) {
    return formatQualifiedRef(
      moveRefIntoTarget(ref, options),
      options.targetSheetName,
      options.outputHostSheetName,
    );
  }

  const {target} = moveReferenceBounds(options);
  if (areSameSheetNames(effectiveSheetName, options.targetSheetName)
    && isBoundsContained(target, {topLeft: ref, bottomRight: ref})) return ErrorType.REF;

  if (
    !wasQualified
    && !areSameSheetNames(effectiveSheetName, options.outputHostSheetName)
  ) {
    return formatQualifiedRef(ref, effectiveSheetName, options.outputHostSheetName);
  }

  return null;
}

function rewriteMovedRangeRef(
  startRef: ParsedCellRefToken,
  endRef: ParsedCellRefToken,
  effectiveSheetName: string,
  wasQualified: boolean,
  options: MoveFormulaReferenceOptions,
): string | null {
  const projected = projectMovedRange(startRef, endRef, effectiveSheetName, options);
  if (projected === "invalid") return ErrorType.REF;
  if (projected === "unsafe") return null;
  if (projected) return formatQualifiedRange(projected.start, projected.end, projected.sheet, options.outputHostSheetName);

  if (
    !wasQualified
    && !areSameSheetNames(effectiveSheetName, options.outputHostSheetName)
  ) {
    return formatQualifiedRange(startRef, endRef, effectiveSheetName, options.outputHostSheetName);
  }

  return null;
}

function areSameSheetNames(left: string, right: string): boolean {
  return left.trim().toUpperCase() === right.trim().toUpperCase();
}

type FormulaReferenceRangeMoveDisposition =
  | "contained"
  | "disjoint"
  | "unsafe";

function classifyFormulaReferenceRangeForMove(
  startRef: ParsedCellRefToken,
  startSheetName: string,
  endRef: ParsedCellRefToken,
  endSheetName: string,
  options: MoveFormulaReferenceOptions,
): FormulaReferenceRangeMoveDisposition {
  if (!areSameSheetNames(startSheetName, endSheetName)) {
    const startMoves = areSameSheetNames(startSheetName, options.sourceSheetName)
      && isRefInsideMoveSource(startRef, options);
    const endMoves = areSameSheetNames(endSheetName, options.sourceSheetName)
      && isRefInsideMoveSource(endRef, options);
    const {target} = moveReferenceBounds(options);
    const overwritten = (ref: ParsedCellRefToken, sheet: string) => areSameSheetNames(sheet, options.targetSheetName)
      && isBoundsContained(target, {topLeft: ref, bottomRight: ref});
    return startMoves || endMoves || overwritten(startRef, startSheetName) || overwritten(endRef, endSheetName) ? "unsafe" : "disjoint";
  }
  const projected = projectMovedRange(startRef, endRef, startSheetName, options);
  return projected === "unsafe" ? "unsafe" : projected ? "contained" : "disjoint";
}

type FormulaToken = ReturnType<typeof tokenize>[number];

interface ParsedRepeatedQualifiedReferenceRange {
  startRef: ParsedCellRefToken;
  startSheetName: string;
  endRef: ParsedCellRefToken;
  endSheetName: string;
  startToken: FormulaToken;
  endToken: FormulaToken;
  endTokenIndex: number;
}

/**
 * Parses reference-range expressions whose second endpoint repeats a sheet
 * qualifier, such as Sheet1!A1:Sheet1!C2. The formula parser intentionally
 * represents these as `referenceRange` rather than the compact `range` node.
 */
function parseRepeatedQualifiedReferenceRange(
  tokens: ReturnType<typeof tokenize>,
  index: number,
  referenceHostSheetName: string,
): ParsedRepeatedQualifiedReferenceRange | null {
  const first = tokens[index];
  if (!first) return null;

  if (
    first.type === TokenType.Identifier
    && tokens[index + 1]?.type === TokenType.Exclamation
    && tokens[index + 2]?.type === TokenType.CellRef
    && tokens[index + 3]?.type === TokenType.Colon
    && tokens[index + 4]?.type === TokenType.Identifier
    && tokens[index + 5]?.type === TokenType.Exclamation
    && tokens[index + 6]?.type === TokenType.CellRef
  ) {
    const startRef = parseCellRefToken(tokens[index + 2]!.value);
    const endRef = parseCellRefToken(tokens[index + 6]!.value);
    if (!startRef || !endRef) return null;
    return {
      startRef,
      startSheetName: first.value,
      endRef,
      endSheetName: tokens[index + 4]!.value,
      startToken: first,
      endToken: tokens[index + 6]!,
      endTokenIndex: index + 6,
    };
  }

  if (
    first.type === TokenType.CellRef
    && tokens[index + 1]?.type === TokenType.Colon
    && tokens[index + 2]?.type === TokenType.Identifier
    && tokens[index + 3]?.type === TokenType.Exclamation
    && tokens[index + 4]?.type === TokenType.CellRef
  ) {
    const startRef = parseCellRefToken(first.value);
    const endRef = parseCellRefToken(tokens[index + 4]!.value);
    if (!startRef || !endRef) return null;
    return {
      startRef,
      startSheetName: referenceHostSheetName,
      endRef,
      endSheetName: tokens[index + 2]!.value,
      startToken: first,
      endToken: tokens[index + 4]!,
      endTokenIndex: index + 4,
    };
  }

  return null;
}

function getUnprovenReferenceRangeStartSheet(
  tokens: ReturnType<typeof tokenize>,
  index: number,
  referenceHostSheetName: string,
): string | null {
  const first = tokens[index];
  if (!first) return null;
  if (
    first.type === TokenType.Identifier
    && tokens[index + 1]?.type === TokenType.Exclamation
    && tokens[index + 2]?.type === TokenType.CellRef
    && tokens[index + 3]?.type === TokenType.Colon
    && tokens[index + 4]?.type !== TokenType.CellRef
  ) {
    return first.value;
  }
  if (
    first.type === TokenType.CellRef
    && tokens[index + 1]?.type === TokenType.Colon
    && tokens[index + 2]?.type !== TokenType.CellRef
  ) {
    return referenceHostSheetName;
  }
  return null;
}

/**
 * Reports unsupported partial or unproven move geometry. Only the Excel-probed
 * nonoverlapping edge-strip shrink is admitted; other cases stay fail-closed.
 */
export function hasPartialFormulaRangeReferenceForMove(
  input: string,
  options: MoveFormulaReferenceOptions,
): boolean {
  const formula = getFormulaInputParts(input);
  if (!formula) return false;

  let tokens;
  try {
    tokens = tokenize(formula.expression, { decimalSeparator: "." });
  } catch {
    return false;
  }

  for (let i = 0; i < tokens.length; i += 1) {
    const token = tokens[i]!;
    if (token.type === TokenType.EOF) break;

    const repeatedRange = parseRepeatedQualifiedReferenceRange(
      tokens,
      i,
      options.referenceHostSheetName,
    );
    if (repeatedRange) {
      if (classifyFormulaReferenceRangeForMove(
        repeatedRange.startRef,
        repeatedRange.startSheetName,
        repeatedRange.endRef,
        repeatedRange.endSheetName,
        options,
      ) === "unsafe") {
        return true;
      }
      i = repeatedRange.endTokenIndex;
      continue;
    }

    const unprovenStartSheet = getUnprovenReferenceRangeStartSheet(
      tokens,
      i,
      options.referenceHostSheetName,
    );
    if (
      unprovenStartSheet
      && (areSameSheetNames(unprovenStartSheet, options.sourceSheetName)
        || areSameSheetNames(unprovenStartSheet, options.targetSheetName))
    ) {
      return true;
    }

    if (
      token.type === TokenType.Identifier
      && tokens[i + 1]?.type === TokenType.Exclamation
      && tokens[i + 2]?.type === TokenType.CellRef
    ) {
      const firstRef = parseCellRefToken(tokens[i + 2]!.value);
      const isRange = tokens[i + 3]?.type === TokenType.Colon
        && tokens[i + 4]?.type === TokenType.CellRef;
      const secondRef = isRange
        ? parseCellRefToken(tokens[i + 4]!.value)
        : null;
      if (
        firstRef
        && secondRef
        && projectMovedRange(firstRef, secondRef, token.value, options) === "unsafe"
      ) {
        return true;
      }
      i += isRange ? 4 : 2;
      continue;
    }

    if (token.type !== TokenType.CellRef) continue;
    if (tokens[i - 1]?.type === TokenType.Exclamation) continue;
    if (
      tokens[i - 1]?.type === TokenType.Colon
      && tokens[i - 2]?.type === TokenType.CellRef
      && tokens[i - 3]?.type === TokenType.Exclamation
    ) {
      continue;
    }

    const isRange = tokens[i + 1]?.type === TokenType.Colon
      && tokens[i + 2]?.type === TokenType.CellRef;
    const firstRef = parseCellRefToken(token.value);
    const secondRef = isRange
      ? parseCellRefToken(tokens[i + 2]!.value)
      : null;
    if (
      firstRef
      && secondRef
      && projectMovedRange(firstRef, secondRef, options.referenceHostSheetName, options) === "unsafe"
    ) {
      return true;
    }
    if (isRange) i += 2;
  }

  return false;
}

/** Excel 16.114.1, probed 2026-11-02: when whole columns (or rows) are cut, A:A
 * inside the cut follows it, one wholly inside the overwritten target is #REF!,
 * and a same-sheet endpoint inside the cut moves while the range stays ordered.
 * Callers pass whole-axis geometry as the full worksheet height (or width). */
function moveAxisRange(ref: ParsedAxisRangeToken, sheetName: string, qualified: boolean, options: MoveFormulaReferenceOptions): string | null {
  const rows = ref.axis === "row", along = rows ? "row" : "col", across = rows ? "col" : "row";
  const acrossLimit = rows ? MAX_COLS : MAX_ROWS;
  const write = (next: ParsedAxisRangeToken, sheet: string) =>
    (qualified || !areSameSheetNames(sheet, options.outputHostSheetName) ? `${serializeSheetName(sheet)}!` : "") + formatAxisRangeToken(next);
  const unchanged = () => qualified || areSameSheetNames(sheetName, options.outputHostSheetName) ? null : write(ref, sheetName);
  if (options.sourceStart[across] !== 0 || options.sourceEnd[across] !== acrossLimit - 1 || options.targetStart[across] !== 0) return unchanged();
  const first = Math.min(options.sourceStart[along], options.sourceEnd[along]), last = Math.max(options.sourceStart[along], options.sourceEnd[along]);
  const delta = options.targetStart[along] - first, low = Math.min(ref.start, ref.end), high = Math.max(ref.start, ref.end);
  const onSource = areSameSheetNames(sheetName, options.sourceSheetName), onTarget = areSameSheetNames(sheetName, options.targetSheetName);
  if (onSource && low >= first && high <= last) return write({...ref, start: ref.start + delta, end: ref.end + delta}, options.targetSheetName);
  if (onTarget && low >= first + delta && high <= last + delta) return ErrorType.REF;
  if (!onSource || !onTarget) return unchanged();
  const follow = (index: number) => index >= first && index <= last ? index + delta : index;
  const start = follow(ref.start), end = follow(ref.end);
  if ((start === ref.start && end === ref.end) || Math.sign(end - start) * Math.sign(ref.end - ref.start) < 0) return unchanged();
  return write({...ref, start, end}, sheetName);
}

export function rewriteFormulaReferencesForMove(
  input: string,
  options: MoveFormulaReferenceOptions,
): string {
  const formula = getFormulaInputParts(input);
  if (!formula) return input;

  // A caller may use this lower-level helper without Workbook's preflight.
  // Keep an unsafe or unproven reference-range expression byte-for-byte intact
  // instead of rewriting one endpoint into a mixed-sheet range.
  if (hasPartialFormulaRangeReferenceForMove(input, options)) return input;

  const prefix = input.slice(0, formula.prefixIndex + 1);
  const body = formula.expression;

  let tokens;
  try {
    tokens = tokenize(body, { decimalSeparator: "." });
  } catch {
    return input;
  }

  let cursor = 0;
  let changed = false;
  let result = "";

  for (let i = 0; i < tokens.length; i += 1) {
    const token = tokens[i];
    if (token.type === TokenType.EOF) break;

    const axis = axisRangeAt(tokens, i);
    if (axis) {
      const moved = moveAxisRange(axis.ref, axis.sheet ?? options.referenceHostSheetName, axis.sheet !== undefined, options);
      if (moved !== null) {
        result += body.slice(cursor, token.position) + moved;
        cursor = axis.token.position + axis.token.value.length;
        changed = true;
      }
      i = axis.last;
      continue;
    }

    const repeatedRange = parseRepeatedQualifiedReferenceRange(
      tokens,
      i,
      options.referenceHostSheetName,
    );
    if (repeatedRange) {
      const disposition = classifyFormulaReferenceRangeForMove(
        repeatedRange.startRef,
        repeatedRange.startSheetName,
        repeatedRange.endRef,
        repeatedRange.endSheetName,
        options,
      );
      const replacement = disposition !== "unsafe" && areSameSheetNames(repeatedRange.startSheetName, repeatedRange.endSheetName)
        ? rewriteMovedRangeRef(repeatedRange.startRef, repeatedRange.endRef, repeatedRange.startSheetName, true, options) : null;
      if (replacement) {
        result += body.slice(cursor, repeatedRange.startToken.position) + replacement;
        cursor = repeatedRange.endToken.position + repeatedRange.endToken.value.length;
        changed = true;
      }
      i = repeatedRange.endTokenIndex;
      continue;
    }

    if (
      token.type === TokenType.Identifier
      && tokens[i + 1]?.type === TokenType.Exclamation
      && tokens[i + 2]?.type === TokenType.CellRef
    ) {
      const firstRefToken = tokens[i + 2]!;
      const firstRef = parseCellRefToken(firstRefToken.value);
      const isRange =
        tokens[i + 3]?.type === TokenType.Colon
        && tokens[i + 4]?.type === TokenType.CellRef;
      if (!firstRef) {
        i += isRange ? 4 : 2;
        continue;
      }

      const replacement = (() => {
        if (isRange) {
          const secondRefToken = tokens[i + 4]!;
          const secondRef = parseCellRefToken(secondRefToken.value);
          return secondRef
            ? rewriteMovedRangeRef(firstRef, secondRef, token.value, true, options)
            : null;
        }

        return rewriteMovedSingleRef(firstRef, token.value, true, options);
      })();

      if (replacement) {
        const endToken = isRange ? tokens[i + 4]! : firstRefToken;
        result += body.slice(cursor, token.position);
        result += replacement;
        cursor = endToken.position + endToken.value.length;
        changed = true;
      }

      i += isRange ? 4 : 2;
      continue;
    }

    if (token.type !== TokenType.CellRef) continue;
    if (tokens[i - 1]?.type === TokenType.Exclamation) continue;
    if (
      tokens[i - 1]?.type === TokenType.Colon
      && tokens[i - 2]?.type === TokenType.CellRef
      && tokens[i - 3]?.type === TokenType.Exclamation
    ) {
      continue;
    }

    const firstRef = parseCellRefToken(token.value);
    if (!firstRef) continue;

    const isRange =
      tokens[i + 1]?.type === TokenType.Colon
      && tokens[i + 2]?.type === TokenType.CellRef;
    const replacement = (() => {
      if (isRange) {
        const secondRefToken = tokens[i + 2]!;
        const secondRef = parseCellRefToken(secondRefToken.value);
        return secondRef
          ? rewriteMovedRangeRef(
              firstRef,
              secondRef,
              options.referenceHostSheetName,
              false,
              options,
            )
          : null;
      }

      return rewriteMovedSingleRef(
        firstRef,
        options.referenceHostSheetName,
        false,
        options,
      );
    })();

    if (replacement) {
      const endToken = isRange ? tokens[i + 2]! : token;
      result += body.slice(cursor, token.position);
      result += replacement;
      cursor = endToken.position + endToken.value.length;
      changed = true;
    }

    if (isRange) {
      i += 2;
    }
  }

  if (!changed) return input;

  result += body.slice(cursor);
  return `${prefix}${result}`;
}

/** Hashable copy-relative syntax without translating through an A1 domain
 * boundary. Absolute coordinates stay literal; relative endpoints become signed
 * offsets from the caller. Equality is a candidate, not proof of lossless rebasing. */
export function relativeFormulaKey(input: string, anchor: Readonly<CellCoord>): string {
  const endpoints: unknown[] = [];
  const point = (coord: Readonly<CellCoord>, flags: {readonly absRow: boolean; readonly absCol: boolean}) => {
    endpoints.push([flags.absRow ? coord.row : coord.row - anchor.row,
      flags.absCol ? coord.col : coord.col - anchor.col, flags.absRow, flags.absCol]);
    return {row: flags.absRow ? coord.row : 0, col: flags.absCol ? coord.col : 0};
  };
  const neutral = rewriteFormulaReferenceCoordinates(input, {hostSheetName: "", targetSheetName: null,
    mapRange(start, end, flags) {return {start: point(start, flags.start), end: point(end, flags.end)};},
    visitMixedSheetEndpoint(coord, flags) {point(coord, flags);},
  });
  // Mixed-sheet endpoints are analysis-only in the coordinate rewriter. Mask
  // their relative coordinates too, keeping literal/structured-reference tokens.
  const parts = getFormulaInputParts(neutral);
  if (!parts) return JSON.stringify([neutral, endpoints]);
  let tokens;
  try {tokens = tokenize(parts.expression, {decimalSeparator: "."});} catch {return JSON.stringify([neutral, endpoints]);}
  let syntax = neutral.slice(0, parts.prefixIndex + 1), cursor = 0;
  for (const token of tokens) {
    if (token.type !== TokenType.CellRef) continue;
    const ref = parseCellRefToken(token.value);
    if (!ref) continue;
    syntax += parts.expression.slice(cursor, token.position)
      + formatCellRefToken({...ref, row: ref.absRow ? ref.row : 0, col: ref.absCol ? ref.col : 0});
    cursor = token.position + token.value.length;
  }
  return JSON.stringify([syntax + parts.expression.slice(cursor), endpoints]);
}
