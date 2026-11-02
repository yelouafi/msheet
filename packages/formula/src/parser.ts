import { decodeStructuredReferenceColumn, isStructuredReferenceEscape } from "./structured-reference-syntax";
import type { ASTNode } from "./ast";
import type { CellRef } from "@msheet/core/types";
import { ErrorType } from "@msheet/core/errors";
import { Token, TokenType } from "./tokens";
import { letterToCol, MAX_COLS, MAX_ROWS } from "@msheet/core/cell-address";
import type { FormulaFunctionRegistryReadView } from "./function-registry";
import { resolveBooleanLiteral } from "./localization";
import type {
  ArrayConstantNode,
  StructuredReferenceArea,
  StructuredReferenceNode,
} from "./ast";

export interface FormulaParserOptions {
  functionRegistry?: FormulaFunctionRegistryReadView;
}

export function parse(
  tokens: Token[],
  options: FormulaParserOptions = {},
): ASTNode {
  let pos = 0;

  function createOmittedArg(position: number): ASTNode {
    return {
      type: "omitted",
      span: { start: position, end: position },
    };
  }

  function peek(): Token {
    return tokens[pos];
  }

  function advance(): Token {
    return tokens[pos++];
  }

  function expect(type: TokenType): Token {
    const token = peek();
    if (token.type !== type) {
      throw new Error(
        `Expected ${TokenType[type]} but got ${TokenType[token.type]} at position ${token.position}`,
      );
    }
    return advance();
  }

  function parseExpression(): ASTNode {
    return parseComparison();
  }

  function parseUnionExpression(): ASTNode {
    const first = parseExpression();
    if (peek().type !== TokenType.Comma) return first;
    const areas: ASTNode[] = [first];
    while (peek().type === TokenType.Comma) {
      advance();
      areas.push(parseExpression());
    }
    return {
      type: "union",
      areas,
      span: {
        start: first.span.start,
        end: areas[areas.length - 1]!.span.end,
      },
    };
  }

  function parseComparison(): ASTNode {
    let left = parseAddition();
    while (
      peek().type === TokenType.GT ||
      peek().type === TokenType.LT ||
      peek().type === TokenType.GTE ||
      peek().type === TokenType.LTE ||
      peek().type === TokenType.EQ ||
      peek().type === TokenType.NEQ
    ) {
      const opTok = advance();
      const op = opTok.value as ">" | "<" | ">=" | "<=" | "=" | "<>";
      const right = parseAddition();
      left = { type: "binaryOp", op, left, right, span: { start: left.span.start, end: right.span.end } };
    }
    return left;
  }

  function parseAddition(): ASTNode {
    let left = parseMultiplication();
    while (
      peek().type === TokenType.Plus ||
      peek().type === TokenType.Minus ||
      peek().type === TokenType.Ampersand
    ) {
      const op = advance().value as "+" | "-" | "&";
      const right = parseMultiplication();
      left = { type: "binaryOp", op, left, right, span: { start: left.span.start, end: right.span.end } };
    }
    return left;
  }

  function parseMultiplication(): ASTNode {
    let left = parseExponentiation();
    while (peek().type === TokenType.Star || peek().type === TokenType.Slash) {
      const op = advance().value as "*" | "/";
      const right = parseExponentiation();
      left = { type: "binaryOp", op, left, right, span: { start: left.span.start, end: right.span.end } };
    }
    return left;
  }

  function parseExponentiation(): ASTNode {
    let left = parsePostfix();
    while (peek().type === TokenType.Caret) {
      advance();
      const right = parsePostfix();
      left = { type: "binaryOp", op: "^", left, right, span: { start: left.span.start, end: right.span.end } };
    }
    return left;
  }

  function parsePostfix(): ASTNode {
    let operand = parseUnary();
    while (peek().type === TokenType.Percent) {
      const token = advance();
      operand = {type: "postfixOp", op: "%", operand,
        span: {start: operand.span.start, end: token.position + 1}};
    }
    return operand;
  }

  function parseReferencePostfix(): ASTNode {
    let operand = parsePrimary();
    while (true) {
      if (peek().type === TokenType.LParen) {
        advance();
        const args: ASTNode[] = [];
        if (peek().type !== TokenType.RParen) {
          while (peek().type !== TokenType.RParen) {
            args.push(parseExpression());
            if (peek().type !== TokenType.Comma) {
              break;
            }
            advance();
          }
        }
        const rParen = expect(TokenType.RParen);
        operand = {
          type: "call",
          callee: operand,
          args,
          span: { start: operand.span.start, end: rParen.position + 1 },
        };
        continue;
      }

      if (peek().type === TokenType.Hash) {
        const opTok = advance();
        operand = {
          type: "postfixOp",
          op: "#",
          operand,
          span: { start: operand.span.start, end: opTok.position + opTok.value.length },
        };
        continue;
      }

      if (peek().type === TokenType.Colon && operand.type !== "name") {
        advance();
        const end = parseReferencePostfix();
        operand = {type: "referenceRange", start: operand, end,
          span: {start: operand.span.start, end: end.span.end}};
        continue;
      }
      break;
    }
    return operand;
  }

  function parseUnary(): ASTNode {
    if (peek().type === TokenType.Plus || peek().type === TokenType.Minus || peek().type === TokenType.At) {
      const opTok = advance();
      const op = opTok.value as "+" | "-" | "@";
      const operand = parseUnary();
      return { type: "unaryOp", op, operand, span: { start: opTok.position, end: operand.span.end } };
    }
    return parseReferencePostfix();
  }

  /**
   * Parse an array-constant literal that starts with `{`.
   * Grammar (Excel semantics):
   *   array-constant  = "{" row { ";" row } "}"
   *   row             = element { "," element }
   *   element         = ["+"|"-"] Number | String | Boolean | Error
   */
  function parseArrayConstant(): ArrayConstantNode {
    const lbrace = advance(); // consume "{"
    const rows: ASTNode[][] = [];
    let currentRow: ASTNode[] = [];

    // Empty array constant "{}" is not valid in Excel but we handle it
    // gracefully rather than throwing.
    if (peek().type !== TokenType.RBrace) {
      while (true) {
        currentRow.push(parseArrayConstantElement());

        const next = peek();
        if (next.type === TokenType.Comma) {
          // Column separator — continue current row
          advance();
          continue;
        }
        if (next.type === TokenType.Semicolon) {
          // Row separator — start a new row
          advance();
          rows.push(currentRow);
          currentRow = [];
          continue;
        }
        // RBrace or unexpected — stop
        break;
      }
    }

    rows.push(currentRow);
    const rbrace = expect(TokenType.RBrace);

    return {
      type: "arrayConstant",
      rows,
      span: { start: lbrace.position, end: rbrace.position + 1 },
    };
  }

  /**
   * Parse a single element inside an array-constant literal.
   * Allowed: Number, String, Boolean, Error, and unary +/- applied to Number.
   */
  function parseArrayConstantElement(): ASTNode {
    const token = peek();

    // Unary +/- applied to a number literal
    if (token.type === TokenType.Plus || token.type === TokenType.Minus) {
      const opTok = advance();
      const numTok = peek();
      if (numTok.type !== TokenType.Number) {
        throw new Error(
          `Expected number after unary ${opTok.value} in array constant at position ${opTok.position}`,
        );
      }
      advance();
      const inner: ASTNode = {
        type: "number",
        literal: numTok.value,
        span: { start: numTok.position, end: numTok.position + numTok.value.length },
      };
      if (opTok.value === "-") {
        return {
          type: "unaryOp",
          op: "-",
          operand: inner,
          span: { start: opTok.position, end: inner.span.end },
        };
      }
      return { ...inner, span: { start: opTok.position, end: inner.span.end } };
    }

    if (token.type === TokenType.Number) {
      advance();
      return {
        type: "number",
        literal: token.value,
        span: { start: token.position, end: token.position + token.value.length },
      };
    }

    if (token.type === TokenType.String) {
      advance();
      return {
        type: "string",
        value: token.value,
        span: { start: token.position, end: token.position + token.value.length + 2 },
      };
    }

    if (token.type === TokenType.Boolean) {
      advance();
      return {
        type: "boolean",
        value: resolveBooleanLiteral(token.value) ?? false,
        span: { start: token.position, end: token.position + token.value.length },
      };
    }

    if (token.type === TokenType.Error) {
      advance();
      return {
        type: "error",
        errorType: token.value.toUpperCase() as ErrorType,
        span: { start: token.position, end: token.position + token.value.length },
      };
    }

    throw new Error(
      `Unexpected token '${token.value}' in array constant at position ${token.position}`,
    );
  }


  function normalizeStructuredReferenceSpecifier(value: string): string {
    return value.trim().replace(/\s+/g, "").toUpperCase();
  }

  function parseStructuredReferenceArea(value: string): StructuredReferenceArea | null {
    switch (normalizeStructuredReferenceSpecifier(value)) {
      case "#ALL":
        return "all";
      case "#DATA":
        return "data";
      case "#HEADERS":
        return "headers";
      case "#TOTALS":
        return "totals";
      case "#THISROW":
        return "thisRow";
      default:
        return null;
    }
  }

  function parseBracketedStructuredReferenceItems(value: string): string[] | null {
    let index = 0;
    const items: string[] = [];

    function skipSpaces(): void {
      while (index < value.length && /\s/.test(value[index])) index++;
    }

    skipSpaces();
    if (value[index] !== "[") return null;

    while (index < value.length) {
      skipSpaces();
      if (value[index] !== "[") {
        throw new Error(`Invalid structured reference item near '${value.slice(index)}'`);
      }
      index++;
      const start = index;
      while (index < value.length && value[index] !== "]") index += isStructuredReferenceEscape(value, index) ? 2 : 1;
      if (index >= value.length) {
        throw new Error("Unterminated structured reference item");
      }
      items.push(value.slice(start, index).trim());
      index++;
      skipSpaces();
      if (index >= value.length) break;
      if (value[index] !== "," && value[index] !== ":") {
        throw new Error(`Unexpected structured reference separator '${value[index]}'`);
      }
      index++;
    }

    return items;
  }

  function parseCurrentRowStructuredReference(value: string): {
    area: StructuredReferenceArea;
    columns: string[];
  } | null {
    const trimmed = value.trim();
    if (!trimmed.startsWith("@")) return null;

    const rest = trimmed.slice(1).trim();
    if (rest === "") {
      return { area: "thisRow", columns: [] };
    }

    if (rest.startsWith("[") && rest.endsWith("]")) {
      return { area: "thisRow", columns: (parseBracketedStructuredReferenceItems(rest) ?? []).map(decodeStructuredReferenceColumn) };
    }

    return { area: "thisRow", columns: [decodeStructuredReferenceColumn(rest)] };
  }

  function parseStructuredReferenceBody(value: string): {
    area?: StructuredReferenceArea;
    columns: string[];
  } {
    if (!value.startsWith("[") || !value.endsWith("]")) {
      throw new Error(`Invalid structured reference: ${value}`);
    }

    const body = value.slice(1, -1).trim();
    if (body === "") {
      throw new Error("Empty structured reference");
    }

    const currentRow = parseCurrentRowStructuredReference(body);
    if (currentRow) return currentRow;

    const items = parseBracketedStructuredReferenceItems(body) ?? [body];
    let area: StructuredReferenceArea | undefined;
    const columns: string[] = [];

    for (const item of items) {
      if (item === "") continue;
      const currentRowItem = parseCurrentRowStructuredReference(item);
      if (currentRowItem) {
        area = currentRowItem.area;
        columns.push(...currentRowItem.columns);
        continue;
      }

      const parsedArea = parseStructuredReferenceArea(item);
      if (parsedArea) {
        area = parsedArea;
        continue;
      }

      columns.push(decodeStructuredReferenceColumn(item));
    }

    return area ? { area, columns } : { columns };
  }

  function parseStructuredReference(
    token: Token,
    tableName?: string,
    spanStart: number = token.position,
  ): StructuredReferenceNode {
    const parsed = parseStructuredReferenceBody(token.value);
    return {
      type: "structuredReference",
      ...(tableName ? { tableName } : {}),
      ...parsed,
      span: {
        start: spanStart,
        end: token.position + token.value.length,
      },
    };
  }

  function parsePrimary(): ASTNode {
    const token = peek();

    // Number
    if (token.type === TokenType.Number) {
      advance();
      return { type: "number", literal: token.value, span: { start: token.position, end: token.position + token.value.length } };
    }

    // String
    if (token.type === TokenType.String) {
      advance();
      // +2 for the quotes
      return { type: "string", value: token.value, span: { start: token.position, end: token.position + token.value.length + 2 } };
    }

    // Boolean
    if (token.type === TokenType.Boolean) {
      advance();
      return {
        type: "boolean",
        value: resolveBooleanLiteral(token.value) ?? false,
        span: { start: token.position, end: token.position + token.value.length },
      };
    }

    // Error literal
    if (token.type === TokenType.Error) {
      advance();
      return {
        type: "error",
        errorType: token.value.toUpperCase() as ErrorType,
        span: { start: token.position, end: token.position + token.value.length },
      };
    }

    if (token.type === TokenType.ColumnRange || token.type === TokenType.RowRange) {
      advance();
      const range = parseAxisRange(token.value);
      return { ...range, span: { start: token.position, end: token.position + token.value.length } };
    }

    // Cell reference (possibly followed by : for range)
    if (token.type === TokenType.CellRef) {
      advance();
      const ref = parseCellReference(token.value);
      const startPos = token.position;

      // Check for range operator
      if (peek().type === TokenType.Colon) {
        advance();
        if (peek().type === TokenType.CellRef) {
          const endToken = expect(TokenType.CellRef);
          const endRef = parseCellReference(endToken.value, ref.sheet);
          return { type: "range", start: ref, end: endRef, span: { start: startPos, end: endToken.position + endToken.value.length } };
        }

        const endExpr = parsePostfix();
        return {
          type: "referenceRange",
          start: {type: "cellRef", ref, span: {start: startPos, end: startPos + token.value.length}},
          end: endExpr,
          span: { start: startPos, end: endExpr.span.end },
        };
      }

      return { type: "cellRef", ref, span: { start: startPos, end: startPos + token.value.length } };
    }

    // Implicit structured reference in the current table, e.g. [@Amount].
    if (token.type === TokenType.StructuredReference) {
      advance();
      return parseStructuredReference(token);
    }

    // Identifier: could be function call or sheet reference
    if (token.type === TokenType.Identifier) {
      advance();
      const startPos = token.position;

      // Sheet reference: Sheet1!A1 or Sheet1!A1:B10
      if (peek().type === TokenType.Exclamation) {
        advance();
        if (peek().type === TokenType.Identifier) {
          const nameToken = advance();
          return {
            type: "name",
            name: nameToken.value,
            qualifier: token.value,
            span: {
              start: startPos,
              end: nameToken.position + (nameToken.sourceLength ?? nameToken.value.length),
            },
          };
        }
        // Excel keeps the qualifier on a deleted reference: 'Sheet'!#REF!.
        // The span covers the qualifier so text rebuilt from spans keeps it.
        if (peek().type === TokenType.Error) {
          const errorToken = advance();
          return {
            type: "error",
            errorType: errorToken.value.toUpperCase() as ErrorType,
            span: { start: startPos, end: errorToken.position + errorToken.value.length },
          };
        }
        if (peek().type === TokenType.ColumnRange || peek().type === TokenType.RowRange) {
          const axis = advance();
          const range = parseAxisRange(axis.value, token.value);
          return { ...range, span: { start: startPos, end: axis.position + axis.value.length } };
        }
        const cellToken = expect(TokenType.CellRef);
        const ref = parseCellReference(cellToken.value, token.value);

        // Check for range
        if (peek().type === TokenType.Colon) {
          advance();
          if (peek().type === TokenType.CellRef) {
            const endToken = expect(TokenType.CellRef);
            const endRef = parseCellReference(endToken.value, token.value);
            return { type: "range", start: ref, end: endRef, span: { start: startPos, end: endToken.position + endToken.value.length } };
          }

          const endExpr = parsePostfix();
          return {
            type: "referenceRange",
            start: {type: "cellRef", ref, span: {start: startPos, end: cellToken.position + cellToken.value.length}},
            end: endExpr,
            span: { start: startPos, end: endExpr.span.end },
          };
        }

        return { type: "cellRef", ref, span: { start: startPos, end: cellToken.position + cellToken.value.length } };
      }

      // Table structured reference: Table1[Amount] or Table1[[#Data],[Amount]]
      if (peek().type === TokenType.StructuredReference) {
        const structuredReferenceToken = advance();
        return parseStructuredReference(structuredReferenceToken, token.value, startPos);
      }

      // Function call: SUM(...)
      if (peek().type === TokenType.LParen) {
        advance();
        const args: ASTNode[] = [];
        const functionDefinition = options.functionRegistry?.resolveFunctionDefinition(token.value);
        const functionId = functionDefinition?.id ?? null;
        const allowOmittedArgs = functionDefinition?.signature?.allowOmittedArguments === true;
        if (peek().type !== TokenType.RParen) {
          while (peek().type !== TokenType.RParen) {
            if (allowOmittedArgs && peek().type === TokenType.Comma) {
              args.push(createOmittedArg(peek().position));
            } else {
              args.push(parseExpression());
            }

            if (peek().type !== TokenType.Comma) {
              break;
            }

            const comma = advance();
            if (allowOmittedArgs && peek().type === TokenType.RParen) {
              args.push(createOmittedArg(comma.position + 1));
              break;
            }
            if (!allowOmittedArgs && peek().type === TokenType.RParen) {
              throw new Error(`Unexpected token ')' at position ${peek().position}`);
            }
          }
        }
        const rParen = expect(TokenType.RParen);
        if (!functionDefinition) {
          return {
            type: "call",
            callee: {
              type: "name",
              name: token.value,
              span: { start: startPos, end: startPos + (token.sourceLength ?? token.value.length) },
            },
            args,
            span: { start: startPos, end: rParen.position + 1 },
          };
        }
        return {
          type: "functionCall",
          functionId,
          sourceName: token.value,
          args,
          span: { start: startPos, end: rParen.position + 1 },
        };
      }

      return {
        type: "name",
        name: token.value,
        span: { start: startPos, end: startPos + (token.sourceLength ?? token.value.length) },
      };
    }

    // Parenthesized expression
    if (token.type === TokenType.LParen) {
      const lp = advance();
      const expr = parseUnionExpression();
      const rp = expect(TokenType.RParen);
      return { ...expr, span: { start: lp.position, end: rp.position + 1 } };
    }

    // Array-constant literal: {elem, elem; elem, elem}
    if (token.type === TokenType.LBrace) {
      return parseArrayConstant();
    }

    throw new Error(
      `Unexpected token '${token.value}' at position ${token.position}`,
    );
  }

  const result = parseUnionExpression();
  if (peek().type !== TokenType.EOF) {
    throw new Error(`Unexpected token '${peek().value}' at position ${peek().position}`);
  }
  return result;
}

/** Decode the same token for parsers and prepared template bindings. */
/** A whole-column (A:A) or whole-row (1:1) reference: a range over every row or column. */
export function parseAxisRange(value: string, sheet?: string): { type: "range"; start: CellRef; end: CellRef } {
  const match = value.match(/^(\$?)([A-Z]+|[0-9]+):(\$?)([A-Z]+|[0-9]+)$/i);
  if (!match) throw new Error(`Invalid axis range: ${value}`);
  const rows = /[0-9]/.test(match[2]);
  const endpoint = (abs: string, text: string, other: number): CellRef => rows
    ? { row: Number(text) - 1, col: other, absRow: abs === "$", absCol: true, sheet }
    : { col: letterToCol(text.toUpperCase()), row: other, absCol: abs === "$", absRow: true, sheet };
  return { type: "range", start: endpoint(match[1], match[2], 0), end: endpoint(match[3], match[4], (rows ? MAX_COLS : MAX_ROWS) - 1) };
}

export function parseCellReference(value: string, sheet?: string): CellRef {
  const match = value.match(/^(\$?)([A-Z]+)(\$?)(\d+)$/i);
  if (!match) throw new Error(`Invalid cell reference: ${value}`);
  const absCol = match[1] === "$";
  const colLetters = match[2].toUpperCase();
  const absRow = match[3] === "$";
  const rowNum = parseInt(match[4], 10);
  return {
    col: letterToCol(colLetters),
    row: rowNum - 1,
    absCol,
    absRow,
    sheet,
  };
}
