import { describe, it, expect } from "vitest";
import type { FormulaDialectOptions } from "../../dialect";
import { tokenize } from "../../tokenizer";
import { TokenType } from "../../tokens";

function tokenizeFormula(input: string, options: FormulaDialectOptions = {}) {
  return tokenize(input, options);
}

describe("tokenizer", () => {
  it("tokenizes numbers", () => {
    const tokens = tokenizeFormula("42");
    expect(tokens[0]).toEqual({ type: TokenType.Number, value: "42", position: 0 });
  });

  it("tokenizes decimal numbers", () => {
    const tokens = tokenizeFormula("3.14");
    expect(tokens[0]).toEqual({ type: TokenType.Number, value: "3.14", position: 0 });
  });

  it("tokenizes decimal comma literals when the decimal separator is comma", () => {
    const tokens = tokenizeFormula("1,5+2", { decimalSeparator: "," });
    expect(tokens.slice(0, 4)).toEqual([
      { type: TokenType.Number, value: "1.5", position: 0 },
      { type: TokenType.Plus, value: "+", position: 3 },
      { type: TokenType.Number, value: "2", position: 4 },
      { type: TokenType.EOF, value: "", position: 5 },
    ]);
  });

  it("tokenizes scientific notation numbers", () => {
    const tokens = tokenizeFormula("1.2e3");
    expect(tokens[0]).toEqual({ type: TokenType.Number, value: "1.2e3", position: 0 });
  });

  it("tokenizes percent numbers", () => {
    const tokens = tokenizeFormula("20%");
    expect(tokens.slice(0, 2)).toEqual([
      { type: TokenType.Number, value: "20", position: 0 },
      { type: TokenType.Percent, value: "%", position: 2 },
    ]);
  });

  it("tokenizes string literals", () => {
    const tokens = tokenizeFormula('"hello world"');
    expect(tokens[0]).toEqual({ type: TokenType.String, value: "hello world", position: 0, sourceLength: 13 });
  });

  it("tokenizes boolean TRUE", () => {
    const tokens = tokenizeFormula("TRUE");
    expect(tokens[0]).toEqual({ type: TokenType.Boolean, value: "TRUE", position: 0 });
  });

  it("tokenizes boolean FALSE", () => {
    const tokens = tokenizeFormula("FALSE");
    expect(tokens[0]).toEqual({ type: TokenType.Boolean, value: "FALSE", position: 0 });
  });

  it("tokenizes localized French booleans", () => {
    expect(tokenizeFormula("VRAI")[0]).toEqual({
      type: TokenType.Boolean,
      value: "VRAI",
      position: 0,
    });
    expect(tokenizeFormula("FAUX")[0]).toEqual({
      type: TokenType.Boolean,
      value: "FAUX",
      position: 0,
    });
  });

  it("tokenizes boolean function names as identifiers when called", () => {
    expect(tokenizeFormula("TRUE()").slice(0, 3)).toEqual([
      { type: TokenType.Identifier, value: "TRUE", position: 0 },
      { type: TokenType.LParen, value: "(", position: 4 },
      { type: TokenType.RParen, value: ")", position: 5 },
    ]);
    expect(tokenizeFormula("VRAI()").slice(0, 3)).toEqual([
      { type: TokenType.Identifier, value: "VRAI", position: 0 },
      { type: TokenType.LParen, value: "(", position: 4 },
      { type: TokenType.RParen, value: ")", position: 5 },
    ]);
  });

  it("tokenizes #N/A error literals", () => {
    expect(tokenizeFormula("#N/A")[0]).toEqual({
      type: TokenType.Error,
      value: "#N/A",
      position: 0,
    });
  });

  it("tokenizes #CALC! error literals", () => {
    expect(tokenizeFormula("#CALC!")[0]).toEqual({
      type: TokenType.Error,
      value: "#CALC!",
      position: 0,
    });
  });

  it("tokenizes cell references", () => {
    const tokens = tokenizeFormula("A1");
    expect(tokens[0]).toEqual({ type: TokenType.CellRef, value: "A1", position: 0 });
  });

  it("tokenizes absolute cell references", () => {
    const tokens = tokenizeFormula("$A$1");
    expect(tokens[0]).toEqual({ type: TokenType.CellRef, value: "$A$1", position: 0 });
  });

  it("tokenizes mixed absolute references", () => {
    const tokens = tokenizeFormula("$A1");
    expect(tokens[0]).toEqual({ type: TokenType.CellRef, value: "$A1", position: 0 });
  });

  it("tokenizes table structured references after digit-suffixed table names", () => {
    expect(tokenizeFormula("Table1[Amount]").slice(0, 3)).toEqual([
      { type: TokenType.Identifier, value: "Table1", position: 0 },
      { type: TokenType.StructuredReference, value: "[Amount]", position: 6 },
      { type: TokenType.EOF, value: "", position: 14 },
    ]);
  });

  it("tokenizes nested structured reference specifiers", () => {
    expect(tokenizeFormula("[[#Data],[Sales Amount]]").slice(0, 2)).toEqual([
      { type: TokenType.StructuredReference, value: "[[#Data],[Sales Amount]]", position: 0 },
      { type: TokenType.EOF, value: "", position: 24 },
    ]);
  });

  it("tokenizes arithmetic operators", () => {
    const tokens = tokenizeFormula("1 + 2 - 3 * 4 / 5");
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
    const tokens = tokenizeFormula("A1^2%");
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
    const tokens = tokenizeFormula("A1 >= B1");
    expect(tokens[1]).toEqual({ type: TokenType.GTE, value: ">=", position: 3 });
  });

  it("tokenizes not-equal operator", () => {
    const tokens = tokenizeFormula("A1 <> B1");
    expect(tokens[1]).toEqual({ type: TokenType.NEQ, value: "<>", position: 3 });
  });

  it("tokenizes function calls", () => {
    const tokens = tokenizeFormula("SUM(A1:B10)");
    const types = tokens.map((t) => t.type);
    expect(types).toEqual([
      TokenType.Identifier, TokenType.LParen,
      TokenType.CellRef, TokenType.Colon,
      TokenType.CellRef, TokenType.RParen,
      TokenType.EOF,
    ]);
  });

  it("keeps digit-suffixed function names as identifiers when called", () => {
    const tokens = tokenizeFormula("LOG10(100000)");
    expect(tokens.slice(0, 4)).toEqual([
      { type: TokenType.Identifier, value: "LOG10", position: 0 },
      { type: TokenType.LParen, value: "(", position: 5 },
      { type: TokenType.Number, value: "100000", position: 6 },
      { type: TokenType.RParen, value: ")", position: 12 },
    ]);
  });

  it("treats semicolons as argument separators when decimal separator is comma", () => {
    const tokens = tokenizeFormula("SOMME(A1;B10)", { decimalSeparator: "," });
    const types = tokens.map((t) => t.type);
    expect(types).toEqual([
      TokenType.Identifier, TokenType.LParen,
      TokenType.CellRef, TokenType.Comma,
      TokenType.CellRef, TokenType.RParen,
      TokenType.EOF,
    ]);
    expect(tokens[3]).toEqual({ type: TokenType.Comma, value: ";", position: 8 });
  });

  it("treats decimal commas as number literals in semicolon-separated function calls", () => {
    const tokens = tokenizeFormula("SOMME(1,5;2)", { decimalSeparator: "," });
    expect(tokens.slice(0, 6)).toEqual([
      { type: TokenType.Identifier, value: "SOMME", position: 0 },
      { type: TokenType.LParen, value: "(", position: 5 },
      { type: TokenType.Number, value: "1.5", position: 6 },
      { type: TokenType.Comma, value: ";", position: 9 },
      { type: TokenType.Number, value: "2", position: 10 },
      { type: TokenType.RParen, value: ")", position: 11 },
    ]);
  });

  it("keeps commas as argument separators in comma-separated function calls", () => {
    const tokens = tokenizeFormula("SUM(1,2)");
    expect(tokens.slice(0, 6)).toEqual([
      { type: TokenType.Identifier, value: "SUM", position: 0 },
      { type: TokenType.LParen, value: "(", position: 3 },
      { type: TokenType.Number, value: "1", position: 4 },
      { type: TokenType.Comma, value: ",", position: 5 },
      { type: TokenType.Number, value: "2", position: 6 },
      { type: TokenType.RParen, value: ")", position: 7 },
    ]);
  });

  it("rejects semicolons in comma-decimal formulas", () => {
    expect(() => tokenizeFormula("SUM(1;2)")).toThrow("Unexpected character ';'");
  });

  it("tokenizes ampersand", () => {
    const tokens = tokenizeFormula('"a" & "b"');
    expect(tokens[1].type).toBe(TokenType.Ampersand);
  });

  it("tokenizes sheet references", () => {
    const tokens = tokenizeFormula("Sheet2!A1");
    expect(tokens[0]).toEqual({ type: TokenType.Identifier, value: "Sheet2", position: 0 });
    expect(tokens[1]).toEqual({ type: TokenType.Exclamation, value: "!", position: 6 });
    expect(tokens[2]).toEqual({ type: TokenType.CellRef, value: "A1", position: 7 });
  });

  it("tokenizes quoted sheet references", () => {
    const tokens = tokenizeFormula("'Input Data'!A1");
    expect(tokens[0]).toEqual({ type: TokenType.Identifier, value: "Input Data", position: 0, sourceLength: 12 });
    expect(tokens[1]).toEqual({ type: TokenType.Exclamation, value: "!", position: 12 });
    expect(tokens[2]).toEqual({ type: TokenType.CellRef, value: "A1", position: 13 });
  });

  it("tokenizes quoted sheet references with escaped apostrophes", () => {
    const tokens = tokenizeFormula("'Bob''s Data'!A1");
    expect(tokens[0]).toEqual({ type: TokenType.Identifier, value: "Bob's Data", position: 0, sourceLength: 13 });
    expect(tokens[1]).toEqual({ type: TokenType.Exclamation, value: "!", position: 13 });
    expect(tokens[2]).toEqual({ type: TokenType.CellRef, value: "A1", position: 14 });
  });

  it("throws on unexpected characters", () => {
    expect(() => tokenizeFormula("~")).toThrow("Unexpected character");
  });

  it("throws on unterminated strings", () => {
    expect(() => tokenizeFormula('"hello')).toThrow("Unterminated string");
  });

  it("throws on unterminated quoted sheet names", () => {
    expect(() => tokenizeFormula("'Input Data!A1")).toThrow("Unterminated sheet name");
  });

  it("skips whitespace", () => {
    const tokens = tokenizeFormula("  1  +  2  ");
    expect(tokens.length).toBe(4); // Number, Plus, Number, EOF
  });
});

it("distinguishes spill postfix from errors and quoted/structured hashes", () => {
  expect(tokenizeFormula(`A1#+#REF!+"A1#"+Table1[Cost'#]`).map(token => [TokenType[token.type], token.value]))
    .toEqual([["CellRef", "A1"], ["Hash", "#"], ["Plus", "+"], ["Error", "#REF!"], ["Plus", "+"], ["String", "A1#"], ["Plus", "+"], ["Identifier", "Table1"], ["StructuredReference", "[Cost'#]"], ["EOF", ""]]);
});

it("tokenizes whole-column references, also sheet-qualified, and leaves look-alikes alone", () => {
  const kinds = (input: string) => tokenizeFormula(input).map(token => [TokenType[token.type], token.value]);
  expect(kinds("a:a+$A:$B")).toEqual([["ColumnRange", "a:a"], ["Plus", "+"], ["ColumnRange", "$A:$B"], ["EOF", ""]]);
  expect(kinds("'Balance N Retraitée'!A:A,S!XFD:XFD")).toEqual([["Identifier", "Balance N Retraitée"], ["Exclamation", "!"],
    ["ColumnRange", "A:A"], ["Comma", ","], ["Identifier", "S"], ["Exclamation", "!"], ["ColumnRange", "XFD:XFD"], ["EOF", ""]]);
  for (const [input, first] of [["XFE:XFE", "Identifier"], ["A:A1", "Identifier"], ["Jan:Dec!A1", "Identifier"], ['"A:A"', "String"],
    ["Table1[[A]:[B]]", "Identifier"], ["A:B(1)", "Identifier"], ["A:$B$1", "Identifier"]] as const) {
    expect(tokenizeFormula(input).some(token => token.type === TokenType.ColumnRange), input).toBe(false);
    expect(TokenType[tokenizeFormula(input)[0].type], input).toBe(first);
  }
});

it("tokenizes whole-row references, also sheet-qualified, and leaves numbers alone", () => {
  const kinds = (input: string) => tokenizeFormula(input).map(token => [TokenType[token.type], token.value]);
  expect(kinds("1:1+$2:$5")).toEqual([["RowRange", "1:1"], ["Plus", "+"], ["RowRange", "$2:$5"], ["EOF", ""]]);
  expect(kinds("'2024'!3:3,S!1048576:1")).toEqual([["Identifier", "2024"], ["Exclamation", "!"], ["RowRange", "3:3"],
    ["Comma", ","], ["Identifier", "S"], ["Exclamation", "!"], ["RowRange", "1048576:1"], ["EOF", ""]]);
  for (const input of ["1:1.5", "0:0", "01:1", "1048577:1", '"1:1"', "A1:1", "2.5:3"])
    expect(tokenizeFormula(input).some(token => token.type === TokenType.RowRange), input).toBe(false);
});

it("decodes Excel doubled quotes, preserves backslashes, and records source widths", () => {
  expect(tokenize('"a""b"')).toEqual([
    {type: TokenType.String, value: 'a"b', position: 0, sourceLength: 6},
    {type: TokenType.EOF, value: "", position: 6},
  ]);
  expect(tokenize('"a\\b"')).toEqual([
    {type: TokenType.String, value: 'a\\b', position: 0, sourceLength: 5},
    {type: TokenType.EOF, value: "", position: 5},
  ]);
  expect(tokenize('"\\"')).toEqual([
    {type: TokenType.String, value: "\\", position: 0, sourceLength: 3},
    {type: TokenType.EOF, value: "", position: 3},
  ]);
  expect(() => tokenize('"a""b')).toThrow("Unterminated string at position 0");
  expect(tokenize('\\amount')[0]).toEqual({type: TokenType.Identifier, value: '\\amount', position: 0});
});
