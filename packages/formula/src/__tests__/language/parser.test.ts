import { describe, it, expect } from "vitest";
import type { FormulaDialectOptions } from "../../dialect";
import { tokenize } from "../../tokenizer";
import { parse } from "../../parser";
import type { ASTNode } from "../../ast";
import { ErrorType } from "@msheet/core/errors";
import { TEST_FORMULA_FUNCTION_REGISTRY } from "../helpers/function-registry";

function parseFormula(input: string, options: FormulaDialectOptions = {}): ASTNode {
  return parse(tokenize(input, options), {
    functionRegistry: TEST_FORMULA_FUNCTION_REGISTRY,
  });
}

describe("parser", () => {
  it("parses number literals", () => {
    expect(parseFormula("42")).toMatchObject({ type: "number", literal: "42" });
  });

  it("preserves scientific notation literals", () => {
    expect(parseFormula("1.2e3")).toMatchObject({ type: "number", literal: "1.2e3" });
  });

  it("parses decimal comma literals when the decimal separator is comma", () => {
    expect(parseFormula("1,5 + 2", { decimalSeparator: "," })).toMatchObject({
      type: "binaryOp",
      op: "+",
      left: { type: "number", literal: "1.5" },
      right: { type: "number", literal: "2" },
    });
  });

  it("parses postfix percent", () => {
    expect(parseFormula("20%")).toMatchObject({
      type: "postfixOp",
      op: "%",
      operand: { type: "number", literal: "20" },
    });
  });

  it("parses exponentiation", () => {
    expect(parseFormula("A1^2")).toMatchObject({
      type: "binaryOp",
      op: "^",
      left: { type: "cellRef" },
      right: { type: "number", literal: "2" },
    });
  });

  it("gives postfix percent higher precedence than exponentiation", () => {
    expect(parseFormula("20%^2")).toMatchObject({
      type: "binaryOp",
      op: "^",
      left: {
        type: "postfixOp",
        op: "%",
        operand: { type: "number", literal: "20" },
      },
      right: { type: "number", literal: "2" },
    });
  });

  it("chains exponentiation left to right", () => {
    expect(parseFormula("2^3^2")).toMatchObject({
      type: "binaryOp",
      op: "^",
      left: {
        type: "binaryOp",
        op: "^",
        left: { type: "number", literal: "2" },
        right: { type: "number", literal: "3" },
      },
      right: { type: "number", literal: "2" },
    });
  });

  it("parses string literals", () => {
    expect(parseFormula('"hello"')).toMatchObject({ type: "string", value: "hello" });
  });

  it("parses boolean literals", () => {
    expect(parseFormula("TRUE")).toMatchObject({ type: "boolean", value: true });
    expect(parseFormula("FALSE")).toMatchObject({ type: "boolean", value: false });
    expect(parseFormula("VRAI")).toMatchObject({ type: "boolean", value: true });
    expect(parseFormula("FAUX")).toMatchObject({ type: "boolean", value: false });
  });

  it("parses #N/A error literals", () => {
    expect(parseFormula("#N/A")).toMatchObject({ type: "error", errorType: ErrorType.NA });
  });

  it("parses #NUM! error literals", () => {
    expect(parseFormula("#NUM!")).toMatchObject({ type: "error", errorType: ErrorType.NUM });
  });

  it("parses cell references", () => {
    const ast = parseFormula("A1");
    expect(ast).toMatchObject({
      type: "cellRef",
      ref: { row: 0, col: 0, absRow: false, absCol: false },
    });
  });

  it("parses absolute cell references", () => {
    const ast = parseFormula("$B$3");
    expect(ast).toMatchObject({
      type: "cellRef",
      ref: { row: 2, col: 1, absRow: true, absCol: true },
    });
  });

  it("parses cell ranges", () => {
    const ast = parseFormula("A1:B10");
    expect(ast.type).toBe("range");
    if (ast.type === "range") {
      expect(ast.start.row).toBe(0);
      expect(ast.start.col).toBe(0);
      expect(ast.end.row).toBe(9);
      expect(ast.end.col).toBe(1);
    }
  });

  it("parses binary addition", () => {
    const ast = parseFormula("1 + 2");
    expect(ast).toMatchObject({
      type: "binaryOp",
      op: "+",
      left: { type: "number", literal: "1" },
      right: { type: "number", literal: "2" },
    });
  });

  it("respects operator precedence (* before +)", () => {
    const ast = parseFormula("1 + 2 * 3");
    expect(ast.type).toBe("binaryOp");
    if (ast.type === "binaryOp") {
      expect(ast.op).toBe("+");
      expect(ast.right).toMatchObject({
        type: "binaryOp",
        op: "*",
        left: { type: "number", literal: "2" },
        right: { type: "number", literal: "3" },
      });
    }
  });

  it("respects parentheses", () => {
    const ast = parseFormula("(1 + 2) * 3");
    expect(ast.type).toBe("binaryOp");
    if (ast.type === "binaryOp") {
      expect(ast.op).toBe("*");
      expect(ast.left).toMatchObject({
        type: "binaryOp",
        op: "+",
        left: { type: "number", literal: "1" },
        right: { type: "number", literal: "2" },
      });
    }
  });

  it("parses unary minus", () => {
    const ast = parseFormula("-5");
    expect(ast).toMatchObject({
      type: "unaryOp",
      op: "-",
      operand: { type: "number", literal: "5" },
    });
  });

  it("parses function calls", () => {
    const ast = parseFormula("SUM(A1:A10)");
    expect(ast.type).toBe("functionCall");
    if (ast.type === "functionCall") {
      expect(ast.functionId).toBe("sum");
      expect(ast.sourceName).toBe("SUM");
      expect(ast.args.length).toBe(1);
      expect(ast.args[0].type).toBe("range");
    }
  });

  it("parses bare identifiers as name references", () => {
    expect(parseFormula("value")).toMatchObject({
      type: "name",
      name: "value",
    });
  });

  it("parses table column structured references", () => {
    expect(parseFormula("Table1[Amount]")).toMatchObject({
      type: "structuredReference",
      tableName: "Table1",
      columns: ["Amount"],
    });
  });

  it("parses structured reference area and column specifiers", () => {
    expect(parseFormula("SalesData[[#Data],[Sales Amount]]")).toMatchObject({
      type: "structuredReference",
      tableName: "SalesData",
      area: "data",
      columns: ["Sales Amount"],
    });
  });

  it("parses structured reference spans with area specifiers", () => {
    expect(parseFormula("SalesData[[#Data],[Qty]:[Sales Amount]]")).toMatchObject({
      type: "structuredReference",
      tableName: "SalesData",
      area: "data",
      columns: ["Qty", "Sales Amount"],
    });
  });

  it("parses implicit current-row structured references", () => {
    expect(parseFormula("[@[Sales Amount]]")).toMatchObject({
      type: "structuredReference",
      area: "thisRow",
      columns: ["Sales Amount"],
    });
  });

  it("parses explicit current-row structured references", () => {
    expect(parseFormula("SalesData[@[Sales Amount]]")).toMatchObject({
      type: "structuredReference",
      tableName: "SalesData",
      area: "thisRow",
      columns: ["Sales Amount"],
    });

    expect(parseFormula("SalesData[[#This Row],[Sales Amount]]")).toMatchObject({
      type: "structuredReference",
      tableName: "SalesData",
      area: "thisRow",
      columns: ["Sales Amount"],
    });
  });

  it("parses structured reference column spans", () => {
    expect(parseFormula("Table1[[Qty]:[Amount]]")).toMatchObject({
      type: "structuredReference",
      tableName: "Table1",
      columns: ["Qty", "Amount"],
    });
  });

  it("parses function calls with multiple args", () => {
    const ast = parseFormula("IF(A1 > 0, A1, 0)");
    expect(ast.type).toBe("functionCall");
    if (ast.type === "functionCall") {
      expect(ast.functionId).toBe("if");
      expect(ast.sourceName).toBe("IF");
      expect(ast.args.length).toBe(3);
    }
  });

  it("parses digit-suffixed function names when called", () => {
    const ast = parseFormula("LOG10(100000)");
    expect(ast.type).toBe("functionCall");
    if (ast.type === "functionCall") {
      expect(ast.functionId).toBe("log10");
      expect(ast.sourceName).toBe("LOG10");
      expect(ast.args).toMatchObject([
        { type: "number", literal: "100000" },
      ]);
    }
  });

  it("parses localized French function calls", () => {
    const ast = parseFormula("SOMME(A1;B1)", { decimalSeparator: "," });
    expect(ast.type).toBe("functionCall");
    if (ast.type === "functionCall") {
      expect(ast.functionId).toBe("sum");
      expect(ast.sourceName).toBe("SOMME");
      expect(ast.args.length).toBe(2);
    }
  });

  it("parses decimal comma literals inside semicolon-separated function calls", () => {
    const ast = parseFormula("SOMME(1,5;2)", { decimalSeparator: "," });
    expect(ast.type).toBe("functionCall");
    if (ast.type === "functionCall") {
      expect(ast.functionId).toBe("sum");
      expect(ast.args).toMatchObject([
        { type: "number", literal: "1.5" },
        { type: "number", literal: "2" },
      ]);
    }
  });

  it("parses lambda parameter names and body references", () => {
    const ast = parseFormula("LAMBDA(r,c,r*c)");
    expect(ast.type).toBe("functionCall");
    if (ast.type === "functionCall") {
      expect(ast.functionId).toBe("lambda");
      expect(ast.args).toMatchObject([
        { type: "name", name: "r" },
        { type: "name", name: "c" },
        {
          type: "binaryOp",
          op: "*",
          left: { type: "name", name: "r" },
          right: { type: "name", name: "c" },
        },
      ]);
    }
  });

  it("parses direct lambda invocation as a call expression", () => {
    const ast = parseFormula("LAMBDA(number,number+1)(1)");
    expect(ast.type).toBe("call");
    if (ast.type === "call") {
      expect(ast.callee).toMatchObject({
        type: "functionCall",
        functionId: "lambda",
      });
      expect(ast.args).toMatchObject([
        { type: "number", literal: "1" },
      ]);
    }
  });

  it("parses a cell ref followed by a reference-returning endpoint expression", () => {
    const ast = parseFormula("A2:CHOOSE(2,A3,A4,A5)");
    expect(ast.type).toBe("referenceRange");
    if (ast.type === "referenceRange") {
      expect(ast.start).toMatchObject({type: "cellRef", ref: { row: 1, col: 0 }});
      expect(ast.end).toMatchObject({
        type: "functionCall",
        functionId: "choose",
      });
    }
  });

  it("parses omitted arguments for functions that support skipped optional args", () => {
    const takeAst = parseFormula("TAKE(A1:C3,,2)");
    expect(takeAst.type).toBe("functionCall");
    if (takeAst.type === "functionCall") {
      expect(takeAst.functionId).toBe("take");
      expect(takeAst.args).toMatchObject([
        { type: "range" },
        { type: "omitted" },
        { type: "number", literal: "2" },
      ]);
    }

    const dropAst = parseFormula("DROP(A1:C3,,2)");
    expect(dropAst.type).toBe("functionCall");
    if (dropAst.type === "functionCall") {
      expect(dropAst.functionId).toBe("drop");
      expect(dropAst.args).toMatchObject([
        { type: "range" },
        { type: "omitted" },
        { type: "number", literal: "2" },
      ]);
    }

    const sequenceAst = parseFormula("SEQUENCE(,4,,2)");
    expect(sequenceAst.type).toBe("functionCall");
    if (sequenceAst.type === "functionCall") {
      expect(sequenceAst.functionId).toBe("sequence");
      expect(sequenceAst.args).toMatchObject([
        { type: "omitted" },
        { type: "number", literal: "4" },
        { type: "omitted" },
        { type: "number", literal: "2" },
      ]);
    }

    const reduceAst = parseFormula("REDUCE(,A1:C3,LAMBDA(a,b,a+b))");
    expect(reduceAst.type).toBe("functionCall");
    if (reduceAst.type === "functionCall") {
      expect(reduceAst.functionId).toBe("reduce");
      expect(reduceAst.args).toMatchObject([
        { type: "omitted" },
        { type: "range" },
        { type: "functionCall", functionId: "lambda" },
      ]);
    }

    const scanAst = parseFormula("SCAN(,A1:C3,LAMBDA(a,b,a+b))");
    expect(scanAst.type).toBe("functionCall");
    if (scanAst.type === "functionCall") {
      expect(scanAst.functionId).toBe("scan");
      expect(scanAst.args).toMatchObject([
        { type: "omitted" },
        { type: "range" },
        { type: "functionCall", functionId: "lambda" },
      ]);
    }

    const tocolAst = parseFormula("TOCOL(A1:C3,,TRUE)");
    expect(tocolAst.type).toBe("functionCall");
    if (tocolAst.type === "functionCall") {
      expect(tocolAst.functionId).toBe("tocol");
      expect(tocolAst.args).toMatchObject([
        { type: "range" },
        { type: "omitted" },
        { type: "boolean", value: true },
      ]);
    }

    const torowAst = parseFormula("TOROW(A1:C3,,TRUE)");
    expect(torowAst.type).toBe("functionCall");
    if (torowAst.type === "functionCall") {
      expect(torowAst.functionId).toBe("torow");
      expect(torowAst.args).toMatchObject([
        { type: "range" },
        { type: "omitted" },
        { type: "boolean", value: true },
      ]);
    }

    const dcountAst = parseFormula("DCOUNT(A1:E8,,G1:G2)");
    expect(dcountAst.type).toBe("functionCall");
    if (dcountAst.type === "functionCall") {
      expect(dcountAst.functionId).toBe("dcount");
      expect(dcountAst.args).toMatchObject([
        { type: "range" },
        { type: "omitted" },
        { type: "range" },
      ]);
    }

    const dcountaAst = parseFormula("DCOUNTA(A1:E8,,G1:G2)");
    expect(dcountaAst.type).toBe("functionCall");
    if (dcountaAst.type === "functionCall") {
      expect(dcountaAst.functionId).toBe("dcounta");
      expect(dcountaAst.args).toMatchObject([
        { type: "range" },
        { type: "omitted" },
        { type: "range" },
      ]);
    }

    const uniqueAst = parseFormula("UNIQUE(A1:C3,,TRUE)");
    expect(uniqueAst.type).toBe("functionCall");
    if (uniqueAst.type === "functionCall") {
      expect(uniqueAst.functionId).toBe("unique");
      expect(uniqueAst.args).toMatchObject([
        { type: "range" },
        { type: "omitted" },
        { type: "boolean", value: true },
      ]);
    }

    const xlookupAst = parseFormula("XLOOKUP(1,A1:A3,B1:B3,,0)");
    expect(xlookupAst.type).toBe("functionCall");
    if (xlookupAst.type === "functionCall") {
      expect(xlookupAst.functionId).toBe("xlookup");
      expect(xlookupAst.args).toMatchObject([
        { type: "number", literal: "1" },
        { type: "range" },
        { type: "range" },
        { type: "omitted" },
        { type: "number", literal: "0" },
      ]);
    }

    const lineStAst = parseFormula("LINEST({2;4;6;8},,FALSE)");
    expect(lineStAst.type).toBe("functionCall");
    if (lineStAst.type === "functionCall") {
      expect(lineStAst.functionId).toBe("linest");
      expect(lineStAst.args).toMatchObject([
        { type: "arrayConstant" },
        { type: "omitted" },
        { type: "boolean", value: false },
      ]);
    }

    const logestAst = parseFormula("LOGEST({2;4;8;16},,FALSE)");
    expect(logestAst.type).toBe("functionCall");
    if (logestAst.type === "functionCall") {
      expect(logestAst.functionId).toBe("logest");
      expect(logestAst.args).toMatchObject([
        { type: "arrayConstant" },
        { type: "omitted" },
        { type: "boolean", value: false },
      ]);
    }

    const trendAst = parseFormula("TREND({2;4;6;8},,{5;6})");
    expect(trendAst.type).toBe("functionCall");
    if (trendAst.type === "functionCall") {
      expect(trendAst.functionId).toBe("trend");
      expect(trendAst.args).toMatchObject([
        { type: "arrayConstant" },
        { type: "omitted" },
        { type: "arrayConstant" },
      ]);
    }

    const growthAst = parseFormula("GROWTH({2;4;8;16},,{5;6})");
    expect(growthAst.type).toBe("functionCall");
    if (growthAst.type === "functionCall") {
      expect(growthAst.functionId).toBe("growth");
      expect(growthAst.args).toMatchObject([
        { type: "arrayConstant" },
        { type: "omitted" },
        { type: "arrayConstant" },
      ]);
    }

    const textSplitAst = parseFormula('TEXTSPLIT("A-b","a",,0,1)');
    expect(textSplitAst.type).toBe("functionCall");
    if (textSplitAst.type === "functionCall") {
      expect(textSplitAst.functionId).toBe("textsplit");
      expect(textSplitAst.args).toMatchObject([
        { type: "string", value: "A-b" },
        { type: "string", value: "a" },
        { type: "omitted" },
        { type: "number", literal: "0" },
        { type: "number", literal: "1" },
      ]);
    }
  });

  it("parses boolean functions when called", () => {
    const ast = parseFormula("TRUE()");
    expect(ast.type).toBe("functionCall");
    if (ast.type === "functionCall") {
      expect(ast.functionId).toBe("true");
      expect(ast.sourceName).toBe("TRUE");
      expect(ast.args).toHaveLength(0);
    }
  });

  it("keeps commas as argument separators in comma-separated function calls", () => {
    const ast = parseFormula("SUM(1,2)");
    expect(ast.type).toBe("functionCall");
    if (ast.type === "functionCall") {
      expect(ast.functionId).toBe("sum");
      expect(ast.args).toMatchObject([
        { type: "number", literal: "1" },
        { type: "number", literal: "2" },
      ]);
    }
  });

  it("parses nested function calls", () => {
    const ast = parseFormula("SUM(A1:A10) + IF(B1 > 0, B1, 0)");
    expect(ast.type).toBe("binaryOp");
  });

  it("parses cross-sheet references", () => {
    const ast = parseFormula("Sheet2!A1");
    expect(ast.type).toBe("cellRef");
    if (ast.type === "cellRef") {
      expect(ast.ref.sheet).toBe("Sheet2");
      expect(ast.ref.row).toBe(0);
      expect(ast.ref.col).toBe(0);
    }
  });

  it("parses cross-sheet ranges", () => {
    const ast = parseFormula("Sheet2!A1:B10");
    expect(ast.type).toBe("range");
    if (ast.type === "range") {
      expect(ast.start.sheet).toBe("Sheet2");
      expect(ast.end.sheet).toBe("Sheet2");
    }
  });

  it("parses nonadjacent reference unions", () => {
    expect(parseFormula("A1:A2,C1:C2")).toMatchObject({
      type: "union",
      areas: [
        { type: "range" },
        { type: "range" },
      ],
    });
  });

  it("parses parenthesized unions as a single function argument", () => {
    expect(parseFormula("AREAS((A1:B2,D1:D3))")).toMatchObject({
      type: "call",
      callee: { type: "name", name: "AREAS" },
      args: [{
        type: "union",
        areas: [{ type: "range" }, { type: "range" }],
      }],
    });
  });

  it("parses quoted cross-sheet references", () => {
    const ast = parseFormula("'Input Data'!A1");
    expect(ast.type).toBe("cellRef");
    if (ast.type === "cellRef") {
      expect(ast.ref.sheet).toBe("Input Data");
      expect(ast.ref.row).toBe(0);
      expect(ast.ref.col).toBe(0);
    }
  });

  it("parses worksheet- and workbook-qualified defined names", () => {
    expect(parseFormula("Sheet2!Rate")).toMatchObject({
      type: "name",
      name: "Rate",
      qualifier: "Sheet2",
    });
    expect(parseFormula("'Input Data'!Rate")).toMatchObject({
      type: "name",
      name: "Rate",
      qualifier: "Input Data",
    });
    expect(parseFormula("WorkbookFile!Rate")).toMatchObject({
      type: "name",
      name: "Rate",
      qualifier: "WorkbookFile",
    });
  });

  it("parses a sheet-qualified #REF! as an error spanning its qualifier", () => {
    expect(parseFormula("'Balance N'!#REF!")).toEqual({
      type: "error", errorType: ErrorType.REF, span: { start: 0, end: 17 },
    });
    expect(parseFormula("Sheet1!#ref!")).toEqual({
      type: "error", errorType: ErrorType.REF, span: { start: 0, end: 12 },
    });
    expect(parseFormula("ROUND('Balance N'!#REF!,2)")).toMatchObject({
      type: "call", args: [{ type: "error", errorType: ErrorType.REF, span: { start: 6, end: 23 } }, { type: "number" }],
    });
    expect(parseFormula("Sheet1!A1")).toMatchObject({ type: "cellRef", ref: { sheet: "Sheet1", row: 0, col: 0 } });
    expect(parseFormula("Sheet1!Rate")).toMatchObject({ type: "name", name: "Rate", qualifier: "Sheet1" });
  });

  it("parses whole-column references as ranges over every row", () => {
    expect(parseFormula("$B:A")).toEqual({
      type: "range", span: { start: 0, end: 4 },
      start: { row: 0, col: 1, absRow: true, absCol: true, sheet: undefined },
      end: { row: 1048575, col: 0, absRow: true, absCol: false, sheet: undefined },
    });
    expect(parseFormula("SUMIF('Balance N'!A:A,\"35*\",'Balance N'!H:H)")).toMatchObject({
      type: "call", args: [
        { type: "range", start: { sheet: "Balance N", col: 0, row: 0 }, end: { sheet: "Balance N", col: 0, row: 1048575 }, span: { start: 6, end: 21 } },
        { type: "string" }, { type: "range", start: { col: 7 }, end: { col: 7 } }],
    });
  });

  it("parses whole-row references as ranges over every column", () => {
    expect(parseFormula("$3:2")).toEqual({
      type: "range", span: { start: 0, end: 4 },
      start: { row: 2, col: 0, absRow: true, absCol: true, sheet: undefined },
      end: { row: 1, col: 16383, absRow: false, absCol: true, sheet: undefined },
    });
    expect(parseFormula("SUM('Q 1'!1:1)")).toMatchObject({ type: "functionCall", args: [{ type: "range", start: { sheet: "Q 1", row: 0 }, end: { row: 0, col: 16383 } }] });
  });

  it("parses quoted cross-sheet ranges", () => {
    const ast = parseFormula("'Input Data'!A1:B10");
    expect(ast.type).toBe("range");
    if (ast.type === "range") {
      expect(ast.start.sheet).toBe("Input Data");
      expect(ast.end.sheet).toBe("Input Data");
    }
  });

  it("parses comparison operators", () => {
    const ast = parseFormula("A1 >= 10");
    expect(ast.type).toBe("binaryOp");
    if (ast.type === "binaryOp") {
      expect(ast.op).toBe(">=");
    }
  });

  it("parses string concatenation", () => {
    const ast = parseFormula('"hello" & " " & "world"');
    expect(ast.type).toBe("binaryOp");
  });

  it("throws on unexpected tokens", () => {
    expect(() => parseFormula("1 +")).toThrow();
  });

  it("throws on trailing tokens", () => {
    expect(() => parseFormula("1 2")).toThrow();
  });

  it("still rejects omitted arguments for functions that do not support them", () => {
    expect(() => parseFormula("SUM(1,,2)")).toThrow();
    expect(() => parseFormula("SUM(1,)")).toThrow();
  });
});

it("parses spill postfix inside unary/percent and both reference-range endpoints", () => {
  const ast = parseFormula("-A1#%");
  expect(ast).toMatchObject({type: "postfixOp", op: "%", operand: {type: "unaryOp", op: "-", operand: {type: "postfixOp", op: "#", operand: {type: "cellRef", ref: {row: 0, col: 0}}}}});
  expect(parseFormula("A1#:A3")).toMatchObject({type: "referenceRange", start: {type: "postfixOp", op: "#"}, end: {type: "cellRef", ref: {row: 2, col: 0}}});
  expect(parseFormula("A1:A2#")).toMatchObject({type: "postfixOp", op: "#", operand: {type: "range"}});
  expect(parseFormula("'Spill Source'!$A$1#")).toMatchObject({type: "postfixOp", op: "#", operand: {ref: {sheet: "Spill Source", absRow: true, absCol: true}}});
});

it("ends decoded Excel string spans at the source closing quote, also in arrays", () => {
  expect(parseFormula('"a""b"')).toEqual({type: "string", value: 'a"b', span: {start: 0, end: 6}});
  expect(parseFormula('{"a""b","c\\d"}')).toMatchObject({type: "arrayConstant", rows: [[
    {type: "string", value: 'a"b', span: {start: 1, end: 7}},
    {type: "string", value: 'c\\d', span: {start: 8, end: 13}},
  ]]});
});
