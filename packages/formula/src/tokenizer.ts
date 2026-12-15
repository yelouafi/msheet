import { Token, TokenType } from "./tokens";
import { isStructuredReferenceEscape } from "./structured-reference-syntax";
import { resolveFormulaDialect, type FormulaDialectOptions } from "./dialect";
import { resolveBooleanLiteral } from "./localization";
import {CURRENT_WORKBOOK_NAME_QUALIFIER} from "@msheet/core/named-ranges";
import {letterToCol, MAX_COLS, MAX_ROWS} from "@msheet/core/cell-address";

const CELL_REF_RE = /^(\$?)([A-Z]+)(\$?)(\d+)/i;
// Excel reads `A:A` as columns even where a name could match; XFD is the last column.
const COLUMN_RANGE_RE = /^\$?([A-Z]{1,3}):\$?([A-Z]{1,3})(?![\w.(!\[$])/i;
const ROW_RANGE_RE = /^\$?([1-9][0-9]{0,6}):\$?([1-9][0-9]{0,6})(?![\w.(!\[$:])/;
const ERROR_LITERAL_RE = /^(#REF!|#DIV\/0!|#NUM!|#VALUE!|#CALC!|#SPILL!|#N\/A|#NAME\?|#NULL!|#CYCLE!)/i;

export function tokenize(
  input: string,
  options: FormulaDialectOptions = {},
): Token[] {
  const dialect = resolveFormulaDialect(options);
  const tokens: Token[] = [];
  let pos = 0;
  // Track brace nesting depth so that ";" inside {…} can be emitted as
  // Semicolon (array-row separator) rather than an unexpected-character error.
  let braceDepth = 0;

  while (pos < input.length) {
    const ch = input[pos];

    // Skip whitespace
    if (ch === " " || ch === "\t") {
      pos++;
      continue;
    }

    // String literal
    if (ch === '"') {
      const start = pos;
      pos++;
      let value = "";
      let closed = false;
      while (pos < input.length) {
        if (input[pos] === '"') {
          if (input[pos + 1] === '"') {
            value += '"';
            pos += 2;
            continue;
          }
          pos++;
          closed = true;
          break;
        }
        value += input[pos++];
      }
      if (!closed) {
        throw new Error(`Unterminated string at position ${start}`);
      }
      tokens.push({ type: TokenType.String, value, position: start, sourceLength: pos - start });
      continue;
    }

    // Quoted sheet/function identifier. We only accept this in places where
    // the parser expects an identifier, such as 'Input Data'!A1.
    if (ch === "'") {
      const start = pos;
      pos++;
      let closed = false;
      let value = "";
      while (pos < input.length) {
        if (input[pos] === "'") {
          if (pos + 1 < input.length && input[pos + 1] === "'") {
            value += "'";
            pos += 2;
            continue;
          }
          pos++;
          tokens.push({ type: TokenType.Identifier, value, position: start, sourceLength: pos - start });
          closed = true;
          break;
        }
        value += input[pos];
        pos++;
      }
      if (!closed) {
        throw new Error(`Unterminated sheet name at position ${start}`);
      }
      continue;
    }

    if (ch === "$" || isDigit(ch)) {
      const rows = input.slice(pos).match(ROW_RANGE_RE);
      if (rows && Number(rows[1]) <= MAX_ROWS && Number(rows[2]) <= MAX_ROWS) {
        tokens.push({ type: TokenType.RowRange, value: rows[0], position: pos });
        pos += rows[0].length;
        continue;
      }
    }

    // Number literal
    if (isNumberStart(input, pos, dialect.decimalSeparator)) {
      const start = pos;
      if (ch === dialect.decimalSeparator) {
        pos++;
      } else {
        while (pos < input.length && isDigit(input[pos])) pos++;
        if (isDecimalSeparator(input, pos, dialect.decimalSeparator)) {
          pos++;
          while (pos < input.length && isDigit(input[pos])) pos++;
        }
      }

      if (pos < input.length && (input[pos] === "e" || input[pos] === "E")) {
        const exponentStart = pos;
        pos++;
        if (pos < input.length && (input[pos] === "+" || input[pos] === "-")) pos++;
        const digitsStart = pos;
        while (pos < input.length && isDigit(input[pos])) pos++;
        if (digitsStart === pos) {
          pos = exponentStart;
        }
      }
      tokens.push({
        type: TokenType.Number,
        value: input.slice(start, pos).replace(dialect.decimalSeparator, "."),
        position: start,
      });
      continue;
    }

    // Error literal
    if (ch === "#") {
      const start = pos;
      const remaining = input.slice(pos);
      const errorMatch = remaining.match(ERROR_LITERAL_RE);
      if (errorMatch && errorMatch.index === 0) {
        const fullMatch = errorMatch[0].toUpperCase();
        tokens.push({ type: TokenType.Error, value: fullMatch, position: start });
        pos += errorMatch[0].length;
        continue;
      }
      tokens.push({type: TokenType.Hash, value: "#", position: pos++});
      continue;
    }

    // Excel structured references, e.g. Table1[Amount], [@Amount], [[#Data],[Amount]].
    if (ch === "[") {
      // SpreadsheetML's book index zero explicitly selects the current workbook.
      // Only recognize it before !; a table column named 0 remains structured.
      if (input.startsWith(CURRENT_WORKBOOK_NAME_QUALIFIER, pos) && /^\s*!/.test(input.slice(pos + 3))) {
        tokens.push({type: TokenType.Identifier, value: CURRENT_WORKBOOK_NAME_QUALIFIER, position: pos});
        pos += 3;
        continue;
      }
      const start = pos;
      let depth = 0;
      while (pos < input.length) {
        if (isStructuredReferenceEscape(input, pos)) { pos += 2; continue; }
        if (input[pos] === "[") {
          depth++;
        } else if (input[pos] === "]") {
          depth--;
          if (depth === 0) {
            pos++;
            break;
          }
        }
        pos++;
      }

      if (depth !== 0) {
        throw new Error(`Unterminated structured reference at position ${start}`);
      }

      tokens.push({
        type: TokenType.StructuredReference,
        value: input.slice(start, pos),
        position: start,
      });
      continue;
    }

    if (ch === "$" || isAlpha(ch)) {
      const columns = input.slice(pos).match(COLUMN_RANGE_RE);
      if (columns && letterToCol(columns[1].toUpperCase()) < MAX_COLS && letterToCol(columns[2].toUpperCase()) < MAX_COLS) {
        tokens.push({ type: TokenType.ColumnRange, value: columns[0], position: pos });
        pos += columns[0].length;
        continue;
      }
    }

    // Cell reference (starting with $) or identifier/cellref (starting with letter)
    if (ch === "$") {
      const start = pos;
      const remaining = input.slice(pos);
      const cellMatch = remaining.match(CELL_REF_RE);
      if (cellMatch && cellMatch.index === 0) {
        const fullMatch = cellMatch[0];
        tokens.push({ type: TokenType.CellRef, value: fullMatch, position: start });
        pos += fullMatch.length;
        continue;
      }
      throw new Error(`Unexpected character '$' at position ${pos}`);
    }

    if (isAlpha(ch) || ch === "\\") {
      const start = pos;
      // Try cell reference first: letters followed by digits, NOT followed by alphanumeric or !
      const remaining = input.slice(pos);
      const cellMatch = ch === "\\" ? null : remaining.match(CELL_REF_RE);
      if (cellMatch && cellMatch.index === 0) {
        const fullMatch = cellMatch[0];
        const afterMatch = pos + fullMatch.length;
        // Only treat as cell ref if not followed by alphanumeric or ! (which would make it an identifier/sheet name)
        if (
          afterMatch >= input.length
          || (
            !isAlphaNumeric(input[afterMatch])
            && input[afterMatch] !== "!"
            && input[afterMatch] !== "("
            && input[afterMatch] !== "["
          )
        ) {
          tokens.push({ type: TokenType.CellRef, value: fullMatch, position: start });
          pos += fullMatch.length;
          continue;
        }
      }

      // Identifier: letters, digits, underscores, dots
      pos++;
      while (pos < input.length && isIdentifierContinue(input[pos])) pos++;
      const word = input.slice(start, pos);
      const nextNonWhitespace = skipFormulaWhitespace(input, pos);

      if (resolveBooleanLiteral(word) !== null && input[nextNonWhitespace] !== "(") {
        tokens.push({ type: TokenType.Boolean, value: word, position: start });
      } else {
        // Could be a sheet name (followed by !) or a function name
        tokens.push({ type: TokenType.Identifier, value: word, position: start });
      }
      continue;
    }

    // Operators and punctuation
    const start = pos;
    switch (ch) {
      case "+": tokens.push({ type: TokenType.Plus, value: "+", position: start }); pos++; break;
      case "-": tokens.push({ type: TokenType.Minus, value: "-", position: start }); pos++; break;
      case "*": tokens.push({ type: TokenType.Star, value: "*", position: start }); pos++; break;
      case "/": tokens.push({ type: TokenType.Slash, value: "/", position: start }); pos++; break;
      case "^": tokens.push({ type: TokenType.Caret, value: "^", position: start }); pos++; break;
      case "%": tokens.push({ type: TokenType.Percent, value: "%", position: start }); pos++; break;
      case "&": tokens.push({ type: TokenType.Ampersand, value: "&", position: start }); pos++; break;
      case "(": tokens.push({ type: TokenType.LParen, value: "(", position: start }); pos++; break;
      case ")": tokens.push({ type: TokenType.RParen, value: ")", position: start }); pos++; break;
      case "{":
        braceDepth++;
        tokens.push({ type: TokenType.LBrace, value: "{", position: start });
        pos++;
        break;
      case "}":
        if (braceDepth > 0) braceDepth--;
        tokens.push({ type: TokenType.RBrace, value: "}", position: start });
        pos++;
        break;
      case ",":
      case ";":
        if (ch === dialect.argumentSeparator) {
          tokens.push({ type: TokenType.Comma, value: ch, position: start });
          pos++;
          break;
        }
        if (ch === ";" && braceDepth > 0) {
          // Semicolon is the row separator inside array-constant literals when
          // the dialect uses "," as its argument separator.
          tokens.push({ type: TokenType.Semicolon, value: ";", position: start });
          pos++;
          break;
        }
        throw new Error(`Unexpected character '${ch}' at position ${pos}`);
      case ":": tokens.push({ type: TokenType.Colon, value: ":", position: start }); pos++; break;
      case "@": tokens.push({type: TokenType.At, value: "@", position: start}); pos++; break;
      case "!": tokens.push({ type: TokenType.Exclamation, value: "!", position: start }); pos++; break;
      case ">":
        if (pos + 1 < input.length && input[pos + 1] === "=") {
          tokens.push({ type: TokenType.GTE, value: ">=", position: start }); pos += 2;
        } else {
          tokens.push({ type: TokenType.GT, value: ">", position: start }); pos++;
        }
        break;
      case "<":
        if (pos + 1 < input.length && input[pos + 1] === "=") {
          tokens.push({ type: TokenType.LTE, value: "<=", position: start }); pos += 2;
        } else if (pos + 1 < input.length && input[pos + 1] === ">") {
          tokens.push({ type: TokenType.NEQ, value: "<>", position: start }); pos += 2;
        } else {
          tokens.push({ type: TokenType.LT, value: "<", position: start }); pos++;
        }
        break;
      case "=":
        tokens.push({ type: TokenType.EQ, value: "=", position: start }); pos++;
        break;
      default:
        throw new Error(`Unexpected character '${ch}' at position ${pos}`);
    }
  }

  tokens.push({ type: TokenType.EOF, value: "", position: pos });
  return tokens;
}

function isDigit(ch: string): boolean {
  return ch >= "0" && ch <= "9";
}

function isNumberStart(
  input: string,
  pos: number,
  decimalSeparator: "." | ",",
): boolean {
  const ch = input[pos];
  if (isDigit(ch)) return true;
  return ch === decimalSeparator && pos + 1 < input.length && isDigit(input[pos + 1]);
}

function isDecimalSeparator(
  input: string,
  pos: number,
  decimalSeparator: "." | ",",
): boolean {
  return pos + 1 < input.length && input[pos] === decimalSeparator && isDigit(input[pos + 1]);
}

function skipFormulaWhitespace(input: string, pos: number): number {
  while (pos < input.length && (input[pos] === " " || input[pos] === "\t")) pos++;
  return pos;
}

function isAlpha(ch: string): boolean {
  return /[\p{L}_]/u.test(ch);
}

function isAlphaNumeric(ch: string): boolean {
  return isAlpha(ch) || isDigit(ch);
}

function isIdentifierContinue(ch: string): boolean {
  return isAlphaNumeric(ch) || ch === ".";
}
