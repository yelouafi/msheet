import type { ASTNode } from "./ast";
import type { CellRef } from "@msheet/core/types";
import { ErrorType } from "@msheet/core/errors";
import { Token, TokenType } from "./tokens";
import { letterToCol } from "@msheet/core/cell-address";
import type { FormulaFunctionRegistry } from "./function-registry";
import { resolveBooleanLiteral } from "./localization";
import type { ArrayConstantNode } from "./ast";

export interface FormulaParserOptions {
  functionRegistry?: FormulaFunctionRegistry;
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

  function allowsOmittedFunctionArgs(functionId: string | null): boolean {
    return (
      functionId === "take"
      || functionId === "drop"
      || functionId === "sequence"
      || functionId === "reduce"
      || functionId === "scan"
      || functionId === "tocol"
      || functionId === "torow"
      || functionId === "unique"
      || functionId === "xlookup"
      || functionId === "dcount"
      || functionId === "dcounta"
      || functionId === "linest"
      || functionId === "logest"
      || functionId === "trend"
      || functionId === "growth"
      || functionId === "textsplit"
    );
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

      if (peek().type === TokenType.Percent) {
        const opTok = advance();
        operand = {
          type: "postfixOp",
          op: "%",
          operand,
          span: { start: operand.span.start, end: opTok.position + opTok.value.length },
        };
        continue;
      }

      break;
    }
    return operand;
  }

  function parseUnary(): ASTNode {
    if (peek().type === TokenType.Plus || peek().type === TokenType.Minus) {
      const opTok = advance();
      const op = opTok.value as "+" | "-";
      const operand = parseUnary();
      return { type: "unaryOp", op, operand, span: { start: opTok.position, end: operand.span.end } };
    }
    return parsePrimary();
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

  function parseCellRef(value: string, sheet?: string): CellRef {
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

    // Cell reference (possibly followed by : for range)
    if (token.type === TokenType.CellRef) {
      advance();
      const ref = parseCellRef(token.value);
      const startPos = token.position;

      // Check for range operator
      if (peek().type === TokenType.Colon) {
        advance();
        if (peek().type === TokenType.CellRef) {
          const endToken = expect(TokenType.CellRef);
          const endRef = parseCellRef(endToken.value, ref.sheet);
          return { type: "range", start: ref, end: endRef, span: { start: startPos, end: endToken.position + endToken.value.length } };
        }

        const endExpr = parsePostfix();
        return {
          type: "referenceRange",
          start: ref,
          end: endExpr,
          span: { start: startPos, end: endExpr.span.end },
        };
      }

      return { type: "cellRef", ref, span: { start: startPos, end: startPos + token.value.length } };
    }

    // Identifier: could be function call or sheet reference
    if (token.type === TokenType.Identifier) {
      advance();
      const startPos = token.position;

      // Sheet reference: Sheet1!A1 or Sheet1!A1:B10
      if (peek().type === TokenType.Exclamation) {
        advance();
        const cellToken = expect(TokenType.CellRef);
        const ref = parseCellRef(cellToken.value, token.value);

        // Check for range
        if (peek().type === TokenType.Colon) {
          advance();
          if (peek().type === TokenType.CellRef) {
            const endToken = expect(TokenType.CellRef);
            const endRef = parseCellRef(endToken.value, token.value);
            return { type: "range", start: ref, end: endRef, span: { start: startPos, end: endToken.position + endToken.value.length } };
          }

          const endExpr = parsePostfix();
          return {
            type: "referenceRange",
            start: ref,
            end: endExpr,
            span: { start: startPos, end: endExpr.span.end },
          };
        }

        return { type: "cellRef", ref, span: { start: startPos, end: cellToken.position + cellToken.value.length } };
      }

      // Function call: SUM(...)
      if (peek().type === TokenType.LParen) {
        advance();
        const args: ASTNode[] = [];
        const functionId = options.functionRegistry?.resolveFunctionDefinition(token.value)?.id ?? null;
        const allowOmittedArgs = allowsOmittedFunctionArgs(functionId);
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
        span: { start: startPos, end: startPos + token.value.length },
      };
    }

    // Parenthesized expression
    if (token.type === TokenType.LParen) {
      const lp = advance();
      const expr = parseExpression();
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

  const result = parseExpression();
  if (peek().type !== TokenType.EOF) {
    throw new Error(`Unexpected token '${peek().value}' at position ${peek().position}`);
  }
  return result;
}
