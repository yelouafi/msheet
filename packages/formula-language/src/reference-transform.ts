import { colToLetter, letterToCol } from "@msheet/core/cell-address";
import { ErrorType } from "@msheet/core/errors";
import { tokenize } from "@msheet/formula/tokenizer";
import { TokenType } from "@msheet/formula/tokens";
import { getFormulaInputParts } from "./input";

const CELL_REF_RE = /^(\$?)([A-Z]+)(\$?)(\d+)$/i;

function shiftCellRefToken(
  token: string,
  rowOffset: number,
  colOffset: number,
): { value: string; valid: boolean } {
  const match = token.match(CELL_REF_RE);
  if (!match) return { value: token, valid: true };

  const absCol = match[1] === "$";
  const col = letterToCol(match[2].toUpperCase());
  const absRow = match[3] === "$";
  const row = parseInt(match[4], 10) - 1;

  const nextCol = absCol ? col : col + colOffset;
  const nextRow = absRow ? row : row + rowOffset;

  if (nextCol < 0 || nextRow < 0) {
    return { value: ErrorType.REF, valid: false };
  }

  return {
    value: `${absCol ? "$" : ""}${colToLetter(nextCol)}${absRow ? "$" : ""}${nextRow + 1}`,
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
