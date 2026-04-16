import { describe, it, expect } from "vitest";
import { tokenize } from "../tokenizer";
import { TokenType } from "../tokens";

describe("tokenizer", () => {
  it("tokenizes numbers", () => {
    const tokens = tokenize("42");
    expect(tokens[0]).toEqual({ type: TokenType.Number, value: "42", position: 0 });
  });

  it("tokenizes decimal numbers", () => {
    const tokens = tokenize("3.14");
    expect(tokens[0]).toEqual({ type: TokenType.Number, value: "3.14", position: 0 });
  });

  it("tokenizes scientific notation numbers", () => {
    const tokens = tokenize("1.2e3");
    expect(tokens[0]).toEqual({ type: TokenType.Number, value: "1.2e3", position: 0 });
  });

  it("tokenizes percent numbers", () => {
    const tokens = tokenize("20%");
    expect(tokens.slice(0, 2)).toEqual([
      { type: TokenType.Number, value: "20", position: 0 },
      { type: TokenType.Percent, value: "%", position: 2 },
    ]);
  });

  it("tokenizes string literals", () => {
    const tokens = tokenize('"hello world"');
    expect(tokens[0]).toEqual({ type: TokenType.String, value: "hello world", position: 0 });
  });

  it("tokenizes boolean TRUE", () => {
    const tokens = tokenize("TRUE");
    expect(tokens[0]).toEqual({ type: TokenType.Boolean, value: "TRUE", position: 0 });
  });

  it("tokenizes boolean FALSE", () => {
    const tokens = tokenize("FALSE");
    expect(tokens[0]).toEqual({ type: TokenType.Boolean, value: "FALSE", position: 0 });
  });

  it("tokenizes localized French booleans", () => {
    expect(tokenize("VRAI")[0]).toEqual({
      type: TokenType.Boolean,
      value: "VRAI",
      position: 0,
    });
    expect(tokenize("FAUX")[0]).toEqual({
      type: TokenType.Boolean,
      value: "FAUX",
      position: 0,
    });
  });

  it("tokenizes cell references", () => {
    const tokens = tokenize("A1");
    expect(tokens[0]).toEqual({ type: TokenType.CellRef, value: "A1", position: 0 });
  });

  it("tokenizes absolute cell references", () => {
    const tokens = tokenize("$A$1");
    expect(tokens[0]).toEqual({ type: TokenType.CellRef, value: "$A$1", position: 0 });
  });

  it("tokenizes mixed absolute references", () => {
    const tokens = tokenize("$A1");
    expect(tokens[0]).toEqual({ type: TokenType.CellRef, value: "$A1", position: 0 });
  });

  it("tokenizes arithmetic operators", () => {
    const tokens = tokenize("1 + 2 - 3 * 4 / 5");
    const types = tokens.map((t) => t.type);
    expect(types).toEqual([
      TokenType.Number, TokenType.Plus,
      TokenType.Number, TokenType.Minus,
      TokenType.Number, TokenType.Star,
      TokenType.Number, TokenType.Slash,
      TokenType.Number, TokenType.EOF,
    ]);
  });

  it("tokenizes exponentiation and postfix percent", () => {
    const tokens = tokenize("A1^2%");
    const types = tokens.map((t) => t.type);
    expect(types).toEqual([
      TokenType.CellRef,
      TokenType.Caret,
      TokenType.Number,
      TokenType.Percent,
      TokenType.EOF,
    ]);
  });

  it("tokenizes comparison operators", () => {
    const tokens = tokenize("A1 >= B1");
    expect(tokens[1]).toEqual({ type: TokenType.GTE, value: ">=", position: 3 });
  });

  it("tokenizes not-equal operator", () => {
    const tokens = tokenize("A1 <> B1");
    expect(tokens[1]).toEqual({ type: TokenType.NEQ, value: "<>", position: 3 });
  });

  it("tokenizes function calls", () => {
    const tokens = tokenize("SUM(A1:B10)");
    const types = tokens.map((t) => t.type);
    expect(types).toEqual([
      TokenType.Identifier, TokenType.LParen,
      TokenType.CellRef, TokenType.Colon,
      TokenType.CellRef, TokenType.RParen,
      TokenType.EOF,
    ]);
  });

  it("treats semicolons as argument separators", () => {
    const tokens = tokenize("SOMME(A1;B10)");
    const types = tokens.map((t) => t.type);
    expect(types).toEqual([
      TokenType.Identifier, TokenType.LParen,
      TokenType.CellRef, TokenType.Comma,
      TokenType.CellRef, TokenType.RParen,
      TokenType.EOF,
    ]);
    expect(tokens[3]).toEqual({ type: TokenType.Comma, value: ";", position: 8 });
  });

  it("tokenizes ampersand", () => {
    const tokens = tokenize('"a" & "b"');
    expect(tokens[1].type).toBe(TokenType.Ampersand);
  });

  it("tokenizes sheet references", () => {
    const tokens = tokenize("Sheet2!A1");
    expect(tokens[0]).toEqual({ type: TokenType.Identifier, value: "Sheet2", position: 0 });
    expect(tokens[1]).toEqual({ type: TokenType.Exclamation, value: "!", position: 6 });
    expect(tokens[2]).toEqual({ type: TokenType.CellRef, value: "A1", position: 7 });
  });

  it("tokenizes quoted sheet references", () => {
    const tokens = tokenize("'Input Data'!A1");
    expect(tokens[0]).toEqual({ type: TokenType.Identifier, value: "Input Data", position: 0 });
    expect(tokens[1]).toEqual({ type: TokenType.Exclamation, value: "!", position: 12 });
    expect(tokens[2]).toEqual({ type: TokenType.CellRef, value: "A1", position: 13 });
  });

  it("tokenizes quoted sheet references with escaped apostrophes", () => {
    const tokens = tokenize("'Bob''s Data'!A1");
    expect(tokens[0]).toEqual({ type: TokenType.Identifier, value: "Bob's Data", position: 0 });
    expect(tokens[1]).toEqual({ type: TokenType.Exclamation, value: "!", position: 13 });
    expect(tokens[2]).toEqual({ type: TokenType.CellRef, value: "A1", position: 14 });
  });

  it("throws on unexpected characters", () => {
    expect(() => tokenize("@")).toThrow("Unexpected character");
  });

  it("throws on unterminated strings", () => {
    expect(() => tokenize('"hello')).toThrow("Unterminated string");
  });

  it("throws on unterminated quoted sheet names", () => {
    expect(() => tokenize("'Input Data!A1")).toThrow("Unterminated sheet name");
  });

  it("skips whitespace", () => {
    const tokens = tokenize("  1  +  2  ");
    expect(tokens.length).toBe(4); // Number, Plus, Number, EOF
  });
});
