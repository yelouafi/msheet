import {tokenize} from "@msheet/formula/tokenizer";
import {TokenType} from "@msheet/formula/tokens";

/** Brackets alone are also structured references and string content. External
 * workbook qualifiers must form the owner of a sheet/name reference before !. */
export function hasExternalDefinedNameReference(expression: string): boolean {
  let tokens;
  try {tokens = tokenize(expression, {decimalSeparator: "."});}
  catch {
    // Retain the existing conservative diagnostic for unsupported syntax; a
    // tokenizer limitation must not hide a previously reported external link.
    return /\[[^\]]+\]/.test(expression);
  }
  return tokens.some((token, index) => {
    const next = tokens[index + 1];
    if (token.type === TokenType.Identifier && next?.type === TokenType.Exclamation)
      return /\[(?!0\])[^\]]+\]/.test(token.value);
    if (token.type !== TokenType.StructuredReference || !/^\[(?!0\])[^\[\]]+\]$/.test(token.value)) return false;
    if (next?.type === TokenType.Exclamation) return true;
    // Unquoted external worksheet names may tokenize as identifiers or cells.
    const sheetToken = (offset: number) => tokens[offset]?.type === TokenType.Identifier || tokens[offset]?.type === TokenType.CellRef;
    return sheetToken(index + 1) && (tokens[index + 2]?.type === TokenType.Exclamation
      || tokens[index + 2]?.type === TokenType.Colon && sheetToken(index + 3) && tokens[index + 4]?.type === TokenType.Exclamation);
  });
}
