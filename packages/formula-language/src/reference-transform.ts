import { colToLetter, letterToCol } from "@msheet/core/cell-address";
import { ErrorType } from "@msheet/core/errors";
import type { CellCoord } from "@msheet/core/types";
import { tokenize } from "@msheet/formula/tokenizer";
import { TokenType } from "@msheet/formula/tokens";
import { getFormulaInputParts } from "./input";
import { serializeSheetName } from "./sheet-names";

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

  if (nextCol < 0 || nextRow < 0) {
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
    tokens = tokenize(body);
  } catch {
    return input;
  }

  let cursor = 0;
  let changed = false;
  let result = "";

  for (let i = 0; i < tokens.length; i++) {
    const token = tokens[i];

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
  oldColumnKey: string,
  newColumnName: string,
): { value: string; changed: boolean } {
  if (isStructuredReferenceSpecifier(value)) {
    return { value, changed: false };
  }

  if (normalizeStructuredReferenceColumnName(value) !== oldColumnKey) {
    return { value, changed: false };
  }

  return { value: newColumnName, changed: true };
}

function renameCurrentRowStructuredReference(
  value: string,
  oldColumnKey: string,
  newColumnName: string,
): { value: string; changed: boolean } {
  const trimmed = value.trim();
  if (!trimmed.startsWith("@")) {
    return renameStructuredReferenceColumnName(value, oldColumnKey, newColumnName);
  }

  const rest = trimmed.slice(1).trim();
  if (rest.startsWith("[") && rest.endsWith("]")) {
    const column = rest.slice(1, -1);
    const renamed = renameStructuredReferenceColumnName(column, oldColumnKey, newColumnName);
    return renamed.changed
      ? { value: `@[${renamed.value}]`, changed: true }
      : { value, changed: false };
  }

  const renamed = renameStructuredReferenceColumnName(rest, oldColumnKey, newColumnName);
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
    while (index < body.length && body[index] !== "]") index += 1;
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

function renameStructuredReferenceTokenValue(
  value: string,
  oldColumnName: string,
  newColumnName: string,
): string {
  if (!value.startsWith("[") || !value.endsWith("]")) return value;

  const oldColumnKey = normalizeStructuredReferenceColumnName(oldColumnName);
  const body = value.slice(1, -1);
  const itemList = splitStructuredReferenceItems(body);

  if (itemList) {
    let changed = false;
    const renamedItems = itemList.items.map((item) => {
      const renamed = renameCurrentRowStructuredReference(item, oldColumnKey, newColumnName);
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

  const renamed = renameCurrentRowStructuredReference(body, oldColumnKey, newColumnName);
  return renamed.changed ? `[${renamed.value}]` : value;
}

export function renameTableColumnRefsInFormula(
  input: string,
  options: RenameTableColumnRefsOptions,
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
        options.oldColumnName,
        options.newColumnName,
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
      options.oldColumnName,
      options.newColumnName,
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

function getStructuredReferenceItemColumnKey(item: string): string | null {
  const trimmed = item.trim();
  if (isStructuredReferenceSpecifier(trimmed)) return null;

  if (trimmed.startsWith("@")) {
    const rest = trimmed.slice(1).trim();
    if (rest.startsWith("[") && rest.endsWith("]")) {
      const column = rest.slice(1, -1);
      return isStructuredReferenceSpecifier(column)
        ? null
        : normalizeStructuredReferenceColumnName(column);
    }
    return rest === "" || isStructuredReferenceSpecifier(rest)
      ? null
      : normalizeStructuredReferenceColumnName(rest);
  }

  return normalizeStructuredReferenceColumnName(trimmed);
}

function structuredReferenceTokenContainsColumn(
  value: string,
  columnKeys: ReadonlySet<string>,
): boolean {
  if (!value.startsWith("[") || !value.endsWith("]")) return false;

  const body = value.slice(1, -1);
  const itemList = splitStructuredReferenceItems(body);
  const items = itemList?.items ?? [body];

  return items.some((item) => {
    const key = getStructuredReferenceItemColumnKey(item);
    return key !== null && columnKeys.has(key);
  });
}

export function invalidateTableColumnRefsInFormula(
  input: string,
  options: InvalidateTableColumnRefsOptions,
): string {
  const formula = getFormulaInputParts(input);
  if (
    !formula
    || (options.columnNames.length === 0 && !options.invalidateEntireTable)
  ) return input;

  const columnKeys = new Set(
    options.columnNames.map((name) => normalizeStructuredReferenceColumnName(name)),
  );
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
      if (
        options.invalidateEntireTable
        || structuredReferenceTokenContainsColumn(structuredRef.value, columnKeys)
      ) {
        result += body.slice(cursor, token.position);
        result += ErrorType.REF;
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

    if (
      options.invalidateEntireTable
      || structuredReferenceTokenContainsColumn(token.value, columnKeys)
    ) {
      result += body.slice(cursor, token.position);
      result += ErrorType.REF;
      cursor = token.position + token.value.length;
      changed = true;
    }
  }

  if (!changed) return input;

  result += body.slice(cursor);
  return `${prefix}${result}`;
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
  const referencesSourceSheet = areSameSheetNames(
    effectiveSheetName,
    options.sourceSheetName,
  );
  const startInside = referencesSourceSheet
    && isRefInsideMoveSource(startRef, options);
  const endInside = referencesSourceSheet
    && isRefInsideMoveSource(endRef, options);

  if (startInside && endInside) {
    return formatQualifiedRange(
      moveRefIntoTarget(startRef, options),
      moveRefIntoTarget(endRef, options),
      options.targetSheetName,
      options.outputHostSheetName,
    );
  }

  if (
    !wasQualified
    && !areSameSheetNames(effectiveSheetName, options.outputHostSheetName)
  ) {
    return formatQualifiedRange(startRef, endRef, effectiveSheetName, options.outputHostSheetName);
  }

  return null;
}

function doesRangeRefPartiallyIntersectMoveSource(
  startRef: ParsedCellRefToken,
  endRef: ParsedCellRefToken,
  effectiveSheetName: string,
  options: MoveFormulaReferenceOptions,
): boolean {
  if (!areSameSheetNames(effectiveSheetName, options.sourceSheetName)) return false;

  const sourceTop = Math.min(options.sourceStart.row, options.sourceEnd.row);
  const sourceBottom = Math.max(options.sourceStart.row, options.sourceEnd.row);
  const sourceLeft = Math.min(options.sourceStart.col, options.sourceEnd.col);
  const sourceRight = Math.max(options.sourceStart.col, options.sourceEnd.col);
  const referenceTop = Math.min(startRef.row, endRef.row);
  const referenceBottom = Math.max(startRef.row, endRef.row);
  const referenceLeft = Math.min(startRef.col, endRef.col);
  const referenceRight = Math.max(startRef.col, endRef.col);
  const intersects = referenceTop <= sourceBottom
    && referenceBottom >= sourceTop
    && referenceLeft <= sourceRight
    && referenceRight >= sourceLeft;
  const contained = referenceTop >= sourceTop
    && referenceBottom <= sourceBottom
    && referenceLeft >= sourceLeft
    && referenceRight <= sourceRight;
  return intersects && !contained;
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
    return startMoves || endMoves ? "unsafe" : "disjoint";
  }
  if (!areSameSheetNames(startSheetName, options.sourceSheetName)) {
    return "disjoint";
  }
  if (doesRangeRefPartiallyIntersectMoveSource(
    startRef,
    endRef,
    startSheetName,
    options,
  )) {
    return "unsafe";
  }
  return isRefInsideMoveSource(startRef, options)
    && isRefInsideMoveSource(endRef, options)
    ? "contained"
    : "disjoint";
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
 * Reports a range token that intersects, but is not wholly contained by, the
 * cells being moved. A contiguous move cannot rewrite such a token as one
 * rectangular reference without silently dropping either its moved or fixed
 * portion, so Workbook uses this as a fail-closed preflight guard.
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
      && areSameSheetNames(unprovenStartSheet, options.sourceSheetName)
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
        && doesRangeRefPartiallyIntersectMoveSource(
          firstRef,
          secondRef,
          token.value,
          options,
        )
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
      && doesRangeRefPartiallyIntersectMoveSource(
        firstRef,
        secondRef,
        options.referenceHostSheetName,
        options,
      )
    ) {
      return true;
    }
    if (isRange) i += 2;
  }

  return false;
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
      if (disposition === "contained") {
        result += body.slice(cursor, repeatedRange.startToken.position);
        result += formatQualifiedRange(
          moveRefIntoTarget(repeatedRange.startRef, options),
          moveRefIntoTarget(repeatedRange.endRef, options),
          options.targetSheetName,
          options.outputHostSheetName,
        );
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
