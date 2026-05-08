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
  return sheetName === outputHostSheetName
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
  return sheetName === outputHostSheetName
    ? `${startLabel}:${endLabel}`
    : `${serializeSheetName(sheetName)}!${startLabel}:${endLabel}`;
}

function rewriteMovedSingleRef(
  ref: ParsedCellRefToken,
  effectiveSheetName: string,
  wasQualified: boolean,
  options: MoveFormulaReferenceOptions,
): string | null {
  if (effectiveSheetName === options.sourceSheetName && isRefInsideMoveSource(ref, options)) {
    return formatQualifiedRef(
      moveRefIntoTarget(ref, options),
      options.targetSheetName,
      options.outputHostSheetName,
    );
  }

  if (
    !wasQualified
    && effectiveSheetName !== options.outputHostSheetName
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
  const startInside = effectiveSheetName === options.sourceSheetName
    && isRefInsideMoveSource(startRef, options);
  const endInside = effectiveSheetName === options.sourceSheetName
    && isRefInsideMoveSource(endRef, options);

  if (startInside && endInside) {
    return formatQualifiedRange(
      moveRefIntoTarget(startRef, options),
      moveRefIntoTarget(endRef, options),
      options.targetSheetName,
      options.outputHostSheetName,
    );
  }

  if (!wasQualified && effectiveSheetName !== options.outputHostSheetName) {
    return formatQualifiedRange(startRef, endRef, effectiveSheetName, options.outputHostSheetName);
  }

  return null;
}

export function rewriteFormulaReferencesForMove(
  input: string,
  options: MoveFormulaReferenceOptions,
): string {
  const formula = getFormulaInputParts(input);
  if (!formula) return input;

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
