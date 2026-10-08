import { tokenize } from "@msheet/formula/tokenizer";
import { TokenType } from "@msheet/formula/tokens";
import { getFormulaInputParts } from "./input";
import { serializeSheetName } from "./sheet-names";

export interface FormulaOwnerNameReplacement {readonly from: string; readonly to: string}
export interface FormulaOwnerNameReplacements {
  readonly sheets: readonly FormulaOwnerNameReplacement[];
  readonly tables: readonly FormulaOwnerNameReplacement[];
}

/** Simultaneous rewriting against original canonical formula tokens. Replacement
 * names are never reconsidered as source names, and string literals stay literal. */
export function rewriteFormulaOwnerNames(input: string, replacements: FormulaOwnerNameReplacements): string {
  const index = (entries: readonly FormulaOwnerNameReplacement[]) => {
    const result = new Map<string, string>();
    for (const {from, to} of entries) {
      if (!from || !to) throw new TypeError("Formula owner names must not be empty.");
      const key = from.toUpperCase();
      if (result.has(key)) throw new TypeError("Duplicate formula owner name replacement.");
      result.set(key, to);
    }
    return result;
  };
  const sheets = index(replacements.sheets), tables = index(replacements.tables);
  const formula = getFormulaInputParts(input);
  if (!formula || !sheets.size && !tables.size) return input;
  const body = formula.expression;
  let tokens;
  try {tokens = tokenize(body, {decimalSeparator: "."});}
  catch {return input;}
  let cursor = 0, result = "", changed = false;
  for (let i = 0; i < tokens.length - 1; i++) {
    const token = tokens[i], next = tokens[i + 1];
    if (token.type !== TokenType.Identifier) continue;
    const sheet = next.type === TokenType.Exclamation;
    const target = sheet ? sheets.get(token.value.toUpperCase())
      : next.type === TokenType.StructuredReference ? tables.get(token.value.toUpperCase()) : undefined;
    if (target === undefined) continue;
    let end = token.position + token.value.length;
    if (body[token.position] === "'") {
      end = token.position + 1;
      while (end < body.length) {
        if (body[end++] !== "'") continue;
        if (body[end] === "'") {end++; continue;}
        break;
      }
    }
    result += body.slice(cursor, token.position) + (sheet ? serializeSheetName(target) : target);
    cursor = end; changed = true;
  }
  return changed ? input.slice(0, formula.prefixIndex + 1) + result + body.slice(cursor) : input;
}
