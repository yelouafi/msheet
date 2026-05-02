import type { FormulaDialectOptions } from "@msheet/formula/dialect";
import { getFormulaInputParts } from "./input";
import { tokenize } from "@msheet/formula/tokenizer";
import { TokenType } from "@msheet/formula/tokens";

const UNQUOTED_SHEET_NAME_RE = /^[A-Za-z_][A-Za-z0-9_]*$/;

export function serializeSheetName(name: string): string {
  if (UNQUOTED_SHEET_NAME_RE.test(name)) {
    return name;
  }
  return `'${name.replace(/'/g, "''")}'`;
}

function quotedIdentifierEnd(input: string, start: number): number {
  let pos = start + 1;
  while (pos < input.length) {
    if (input[pos] === "'") {
      if (pos + 1 < input.length && input[pos + 1] === "'") {
        pos += 2;
        continue;
      }
      return pos + 1;
    }
    pos++;
  }
  return input.length;
}

export function renameSheetRefsInFormula(
  input: string,
  oldName: string,
  newName: string,
  dialectOptions: FormulaDialectOptions = {},
): string {
  const formula = getFormulaInputParts(input);
  if (!formula) return input;

  const body = formula.expression;
  let tokens;
  try {
    try {
      tokens = tokenize(body, dialectOptions);
    } catch {
      tokens = tokenize(body);
    }
  } catch {
    return input;
  }

  let changed = false;
  let cursor = 0;
  let result = "";

  for (let i = 0; i < tokens.length - 1; i++) {
    const token = tokens[i];
    const next = tokens[i + 1];
    if (
      token.type !== TokenType.Identifier ||
      next.type !== TokenType.Exclamation ||
      token.value !== oldName
    ) {
      continue;
    }

    const tokenEnd =
      body[token.position] === "'"
        ? quotedIdentifierEnd(body, token.position)
        : token.position + token.value.length;

    result += body.slice(cursor, token.position);
    result += serializeSheetName(newName);
    cursor = tokenEnd;
    changed = true;
  }

  if (!changed) return input;

  result += body.slice(cursor);
  return `${input.slice(0, formula.prefixIndex + 1)}${result}`;
}
