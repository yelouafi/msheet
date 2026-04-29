import { afterEach, describe, it, expect, vi } from "vitest";
import type { ASTNode } from "../../ast";
import type { FormulaDialectOptions } from "../../dialect";
import { tokenize } from "../../tokenizer";
import { parse } from "../../parser";
import { evaluate, EvalContext } from "../../evaluator";
import type { CellValue } from "@msheet/core/types";
import { SpreadsheetError, ErrorType } from "@msheet/core/errors";
import { numberBackend } from "@msheet/core/numeric";
import { unwrapCellValue } from "../../../../test-utils/cell-values";
import { buildDateSerial, buildTimeSerial, type DateOrderPreference } from "@msheet/core/temporal";
import { isArrayValue, isReferenceValue } from "../../reference-value";

function toCellValue(value: CellValue | number): CellValue {
  return typeof value === "number" ? numberBackend.fromNumber(value) : value;
}

interface ContextOptions {
  locale?: string;
  dateOrderPreference?: DateOrderPreference;
  decimalSeparator?: string;
  thousandsSeparator?: string;
  now?: Date;
  cellInputs?: Record<string, string>;
  filteredRows?: Iterable<number>;
  hiddenRows?: Iterable<number>;
  currentCell?: {
    row: number;
    col: number;
  };
}

function makeContext(
  cells: Record<string, CellValue | number> = {},
  options: ContextOptions = {},
): EvalContext {
  const filteredRows = new Set(options.filteredRows ?? []);
  const hiddenRows = new Set(options.hiddenRows ?? []);
  return {
    currentSheet: "Sheet1",
    currentCell: options.currentCell ?? { row: 0, col: 0 },
    numeric: numberBackend,
    locale: options.locale,
    dateOrderPreference: options.dateOrderPreference ?? "browser",
    decimalSeparator: options.decimalSeparator,
    thousandsSeparator: options.thousandsSeparator,
    now: options.now,
    getCellValue(_sheet: string, row: number, col: number): CellValue {
      const key = `${row},${col}`;
      return key in cells ? toCellValue(cells[key]) : null;
    },
    getCellInput(_sheet: string, row: number, col: number): string | null {
      const key = `${row},${col}`;
      return options.cellInputs?.[key] ?? null;
    },
    isRowFiltered(_sheet: string, row: number): boolean {
      return filteredRows.has(row);
    },
    isRowManuallyHidden(_sheet: string, row: number): boolean {
      return hiddenRows.has(row);
    },
    getRangeValues(_sheet: string, startRow: number, startCol: number, endRow: number, endCol: number): CellValue[][] {
      const result: CellValue[][] = [];
      for (let r = startRow; r <= endRow; r++) {
        const row: CellValue[] = [];
        for (let c = startCol; c <= endCol; c++) {
          const key = `${r},${c}`;
          row.push(key in cells ? toCellValue(cells[key]) : null);
        }
        result.push(row);
      }
      return result;
    },
  };
}

function evalFormula(
  input: string,
  cells: Record<string, CellValue | number> = {},
  options: FormulaDialectOptions = {},
  contextOptions: ContextOptions = {},
): CellValue {
  const ast = parse(tokenize(input, options));
  return unwrapCellValue(evaluate(ast, makeContext(cells, contextOptions))) as CellValue;
}

function unwrapMatrix(values: CellValue[][]) {
  return values.map((row) => row.map((cell) => unwrapCellValue(cell ?? null)));
}

const EXCEL_1900_MONTH_START_SERIALS = [1, 32, 61, 92, 122, 153, 183, 214, 245, 275, 306, 336];

function numberNode(value: number): ASTNode {
  const literal = String(value);
  return {
    type: "number",
    literal,
    span: { start: 0, end: literal.length },
  };
}

function dateCallNode(year: number, month: number, day: number): ASTNode {
  return {
    type: "functionCall",
    functionId: "date",
    sourceName: "DATE",
    args: [
      numberNode(year),
      numberNode(month),
      numberNode(day),
    ],
    span: { start: 0, end: 0 },
  };
}

afterEach(() => {
  vi.restoreAllMocks();
});

describe("evaluator", () => {
  describe("literals", () => {
    it("evaluates numbers", () => {
      expect(evalFormula("42")).toBe(42);
    });

    it("evaluates scientific notation numbers", () => {
      expect(evalFormula("1.2e3")).toBe(1200);
    });

    it("evaluates decimal comma literals when the decimal separator is comma", () => {
      expect(evalFormula("1,5 + 2", {}, { decimalSeparator: "," })).toBe(3.5);
    });

    it("evaluates postfix percent", () => {
      expect(evalFormula("20%")).toBe(0.2);
    });

    it("evaluates strings", () => {
      expect(evalFormula('"hello"')).toBe("hello");
    });

    it("evaluates booleans", () => {
      expect(evalFormula("TRUE")).toBe(true);
      expect(evalFormula("FALSE")).toBe(false);
      expect(evalFormula("VRAI")).toBe(true);
      expect(evalFormula("FAUX")).toBe(false);
    });
  });

  describe("arithmetic", () => {
    it("adds", () => expect(evalFormula("1 + 2")).toBe(3));
    it("subtracts", () => expect(evalFormula("10 - 3")).toBe(7));
    it("multiplies", () => expect(evalFormula("4 * 5")).toBe(20));
    it("multiplies by percent literals", () => expect(evalFormula("200 * 20%")).toBe(40));
    it("applies postfix percent to expressions", () => expect(evalFormula("(10 + 5)%")).toBe(0.15));
    it("evaluates exponentiation", () => expect(evalFormula("2^3")).toBe(8));
    it("gives postfix percent higher precedence than exponentiation", () => expect(evalFormula("20%^2")).toBeCloseTo(0.04));
    it("chains exponentiation left to right", () => expect(evalFormula("2^3^2")).toBe(64));
    it("divides", () => expect(evalFormula("10 / 4")).toBe(2.5));
    it("respects precedence", () => expect(evalFormula("1 + 2 * 3")).toBe(7));
    it("respects parentheses", () => expect(evalFormula("(1 + 2) * 3")).toBe(9));
    it("handles unary minus", () => expect(evalFormula("-5")).toBe(-5));
    it("handles double negation", () => expect(evalFormula("--5")).toBe(5));

    it("returns #DIV/0! on division by zero", () => {
      const result = evalFormula("10 / 0");
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.DIV0);
    });
  });

  describe("string concatenation", () => {
    it("concatenates with &", () => {
      expect(evalFormula('"hello" & " " & "world"')).toBe("hello world");
    });
  });

  describe("comparisons", () => {
    it("greater than", () => expect(evalFormula("5 > 3")).toBe(true));
    it("less than", () => expect(evalFormula("3 < 5")).toBe(true));
    it("equal", () => expect(evalFormula("5 = 5")).toBe(true));
    it("not equal", () => expect(evalFormula("5 <> 3")).toBe(true));
    it("greater or equal", () => expect(evalFormula("5 >= 5")).toBe(true));
    it("less or equal", () => expect(evalFormula("3 <= 5")).toBe(true));
  });

  describe("array expressions", () => {
    it("evaluates bare ranges as reference results", () => {
      const cells = {
        "0,0": 1,
        "0,1": 2,
        "1,0": 3,
        "1,1": 4,
      };

      const result = evaluate(parse(tokenize("A1:B2")), makeContext(cells));
      expect(isReferenceValue(result)).toBe(true);
      if (!isReferenceValue(result)) {
        throw new Error("Expected a reference result");
      }
      expect(result.height).toBe(2);
      expect(result.width).toBe(2);
      expect(unwrapMatrix(result.values)).toEqual([
        [1, 2],
        [3, 4],
      ]);
    });

    it("lifts numeric comparisons over arrays", () => {
      const cells = {
        "0,0": 1,
        "1,0": 2,
        "2,0": 3,
      };

      const result = evaluate(parse(tokenize("A1:A3>1")), makeContext(cells));
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      expect(unwrapMatrix(result.values)).toEqual([
        [false],
        [true],
        [true],
      ]);
    });

    it("lifts string comparisons over arrays", () => {
      const cells = {
        "0,0": "x",
        "1,0": "y",
        "2,0": "X",
      };

      const result = evaluate(parse(tokenize('A1:A3="x"')), makeContext(cells));
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      expect(unwrapMatrix(result.values)).toEqual([
        [true],
        [false],
        [true],
      ]);
    });

    it("lifts matching array comparisons element-wise", () => {
      const cells = {
        "0,0": 1,
        "1,0": 2,
        "2,0": 3,
        "0,1": 1,
        "1,1": 0,
        "2,1": 3,
      };

      const result = evaluate(parse(tokenize("A1:A3=B1:B3")), makeContext(cells));
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      expect(unwrapMatrix(result.values)).toEqual([
        [true],
        [false],
        [true],
      ]);
    });

    it("returns #VALUE! for mismatched array comparison shapes", () => {
      const cells = {
        "0,0": 1,
        "1,0": 2,
        "2,0": 3,
        "0,1": 1,
        "1,1": 2,
      };

      const result = evaluate(parse(tokenize("A1:A3=B1:B2")), makeContext(cells));
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);
    });

    it("lifts arithmetic and concatenation operators over arrays", () => {
      const cells = {
        "0,0": 1,
        "1,0": 2,
        "2,0": 3,
        "0,1": 10,
        "1,1": 20,
        "2,1": 30,
        "0,2": "x",
        "1,2": "y",
        "2,2": "z",
      };
      const context = makeContext(cells);

      const expectLiftedArray = (formula: string, expected: Array<Array<CellValue | number>>) => {
        const result = evaluate(parse(tokenize(formula)), context);
        expect(isArrayValue(result)).toBe(true);
        if (!isArrayValue(result)) {
          throw new Error("Expected a computed array result");
        }
        expect(unwrapMatrix(result.values)).toEqual(expected);
      };

      expectLiftedArray("A1:A3+1", [[2], [3], [4]]);
      expectLiftedArray("A1:A3+B1:B3", [[11], [22], [33]]);
      expectLiftedArray("B1:B3-A1:A3", [[9], [18], [27]]);
      expectLiftedArray("A1:A3*B1:B3", [[10], [40], [90]]);
      expectLiftedArray("B1:B3/10", [[1], [2], [3]]);
      expectLiftedArray("A1:A3^2", [[1], [4], [9]]);
      expectLiftedArray('C1:C3&"!"', [["x!"], ["y!"], ["z!"]]);
    });

    it("propagates operator errors cell-by-cell and returns #VALUE! for mismatched shapes", () => {
      const cells = {
        "0,0": 20,
        "1,0": 30,
        "2,0": 40,
        "0,1": 10,
        "1,1": 0,
        "2,1": 5,
        "0,2": 1,
        "1,2": 2,
      };

      const result = evaluate(parse(tokenize("A1:A3/B1:B3")), makeContext(cells));
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      const values = unwrapMatrix(result.values);
      expect(values[0][0]).toBe(2);
      expect(values[1][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[1][0] as SpreadsheetError).type).toBe(ErrorType.DIV0);
      expect(values[2][0]).toBe(8);

      const mismatchResult = evaluate(parse(tokenize("A1:A3+C1:C2")), makeContext(cells));
      expect(mismatchResult).toBeInstanceOf(SpreadsheetError);
      expect((mismatchResult as SpreadsheetError).type).toBe(ErrorType.VALUE);
    });

    it("supports lifted arithmetic masks feeding FILTER", () => {
      const cells = {
        "0,0": "x",
        "1,0": "y",
        "2,0": "x",
        "3,0": "x",
        "0,1": 10,
        "1,1": 20,
        "2,1": 30,
        "3,1": 40,
      };

      const result = evaluate(
        parse(tokenize('FILTER(B1:B4,(A1:A4="x")*(B1:B4>10),"none")')),
        makeContext(cells),
      );
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      expect(unwrapMatrix(result.values)).toEqual([
        [30],
        [40],
      ]);
    });

    it("lifts SEARCH and ISNUMBER for FILTER-style predicate composition", () => {
      const cells = {
        "0,0": "apple pie",
        "1,0": "berry tart",
        "2,0": "apricot jam",
        "3,0": null,
        "4,0": "melon bowl",
        "0,1": 101,
        "0,2": "apple",
        "1,1": 202,
        "1,2": "berry",
        "2,1": 303,
        "2,2": "apricot",
        "3,1": 404,
        "3,2": "empty",
        "4,1": 505,
        "4,2": "melon",
        "0,4": "ap",
      };

      const searchResult = evaluate(parse(tokenize("SEARCH(E1,A1:A5)")), makeContext(cells));
      expect(isArrayValue(searchResult)).toBe(true);
      if (!isArrayValue(searchResult)) {
        throw new Error("Expected a computed array result");
      }

      const searchValues = unwrapMatrix(searchResult.values);
      expect(searchValues[0][0]).toBe(1);
      expect(searchValues[1][0]).toBeInstanceOf(SpreadsheetError);
      expect((searchValues[1][0] as SpreadsheetError).type).toBe(ErrorType.VALUE);
      expect(searchValues[2][0]).toBe(1);
      expect(searchValues[3][0]).toBeInstanceOf(SpreadsheetError);
      expect((searchValues[3][0] as SpreadsheetError).type).toBe(ErrorType.VALUE);
      expect(searchValues[4][0]).toBeInstanceOf(SpreadsheetError);
      expect((searchValues[4][0] as SpreadsheetError).type).toBe(ErrorType.VALUE);

      const predicateResult = evaluate(
        parse(tokenize("ISNUMBER(SEARCH(E1,A1:A5))")),
        makeContext(cells),
      );
      expect(isArrayValue(predicateResult)).toBe(true);
      if (!isArrayValue(predicateResult)) {
        throw new Error("Expected a computed array result");
      }
      expect(unwrapMatrix(predicateResult.values)).toEqual([
        [true],
        [false],
        [true],
        [false],
        [false],
      ]);

      const filteredResult = evaluate(
        parse(tokenize('FILTER(B1:C5,ISNUMBER(SEARCH(E1,A1:A5)),"No Match")')),
        makeContext(cells),
      );
      expect(isArrayValue(filteredResult)).toBe(true);
      if (!isArrayValue(filteredResult)) {
        throw new Error("Expected a computed array result");
      }
      expect(unwrapMatrix(filteredResult.values)).toEqual([
        [101, "apple"],
        [303, "apricot"],
      ]);
    });

    it("lifts unary text helpers over arrays", () => {
      const cells = {
        "0,0": "hello",
        "1,0": 42,
        "2,0": null,
        "0,1": "hello",
        "1,1": "MiXeD",
        "2,1": true,
        "0,2": "  hello   world  ",
        "1,2": "one space",
        "2,2": null,
        "0,3": "a" + "\u0000" + "b" + "\u0007" + "c",
        "1,3": "clean",
        "2,3": null,
      };
      const context = makeContext(cells);

      const expectLiftedArray = (formula: string, expected: Array<Array<CellValue | number>>) => {
        const result = evaluate(parse(tokenize(formula)), context);
        expect(isArrayValue(result)).toBe(true);
        if (!isArrayValue(result)) {
          throw new Error("Expected a computed array result");
        }
        expect(unwrapMatrix(result.values)).toEqual(expected);
      };

      expectLiftedArray("LEN(A1:A3)", [[5], [2], [0]]);
      expectLiftedArray("UPPER(B1:B3)", [["HELLO"], ["MIXED"], ["TRUE"]]);
      expectLiftedArray("LOWER(B1:B3)", [["hello"], ["mixed"], ["true"]]);
      expectLiftedArray("TRIM(C1:C3)", [["hello world"], ["one space"], [""]]);
      expectLiftedArray("CLEAN(D1:D3)", [["abc"], ["clean"], [""]]);
    });

    it("lifts the remaining text helper batch over arrays", () => {
      const cells = {
        "0,0": "alpha",
        "1,0": "beta",
        "2,0": "gamma",
        "0,1": 1,
        "1,1": 2,
        "2,1": 3,
        "0,2": 2,
        "1,2": 2,
        "2,2": 2,
        "0,3": "a",
        "1,3": "t",
        "2,3": "m",
        "0,4": "o",
        "1,4": "z",
        "2,4": "n",
        "0,5": 2,
        "1,5": 1,
        "2,5": 1,
        "0,6": 2,
        "1,6": 1,
        "2,6": 3,
        "0,7": "two words",
        "1,7": "MIXED-case",
        "2,7": "3rd STREET",
        "0,8": "ha",
        "1,8": "xo",
        "2,8": "!",
      };
      const context = makeContext(cells);

      const expectLiftedArray = (formula: string, expected: Array<Array<CellValue | number>>) => {
        const result = evaluate(parse(tokenize(formula)), context);
        expect(isArrayValue(result)).toBe(true);
        if (!isArrayValue(result)) {
          throw new Error("Expected a computed array result");
        }
        expect(unwrapMatrix(result.values)).toEqual(expected);
      };

      expectLiftedArray("LEFT(A1:A3,B1:B3)", [["a"], ["be"], ["gam"]]);
      expectLiftedArray("RIGHT(A1:A3,B1:B3)", [["a"], ["ta"], ["mma"]]);
      expectLiftedArray("MID(A1:A3,G1:G3,B1:B3)", [["l"], ["be"], ["mma"]]);
      expectLiftedArray("SUBSTITUTE(A1:A3,D1:D3,E1:E3)", [["olpho"], ["beza"], ["ganna"]]);
      expectLiftedArray("SUBSTITUTE(A1:A3,D1:D3,E1:E3,F1:F3)", [["alpho"], ["beza"], ["ganma"]]);
      expectLiftedArray("REPLACE(A1:A3,B1:B3,1,E1:E3)", [["olpha"], ["bzta"], ["ganma"]]);
      expectLiftedArray("PROPER(H1:H3)", [["Two Words"], ["Mixed-Case"], ["3Rd Street"]]);
      expectLiftedArray("REPT(I1:I3,B1:B3)", [["ha"], ["xoxo"], ["!!!"]]);
    });

    it("preserves per-cell validation errors for lifted remaining text helpers", () => {
      const cells = {
        "0,0": "alpha",
        "1,0": "beta",
        "2,0": "gamma",
        "0,1": 1,
        "1,1": -1,
        "2,1": 3,
      };

      const result = evaluate(parse(tokenize("LEFT(A1:A3,B1:B3)")), makeContext(cells));
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }

      const values = unwrapMatrix(result.values);
      expect(values[0][0]).toBe("a");
      expect(values[1][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[1][0] as SpreadsheetError).type).toBe(ErrorType.VALUE);
      expect(values[2][0]).toBe("gam");
    });

    it("applies omitted RIGHT defaults when lifting over arrays", () => {
      const cells = {
        "0,0": "alpha",
        "1,0": "bet",
        "2,0": "omic",
      };

      const result = evaluate(parse(tokenize("RIGHT(A1:A3)")), makeContext(cells));
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }

      expect(unwrapMatrix(result.values)).toEqual([["a"], ["t"], ["c"]]);
    });

    it("lifts CHAR, CODE, and T over arrays", () => {
      const cells = {
        "0,0": 65,
        "1,0": 66,
        "2,0": 0,
        "3,0": new SpreadsheetError(ErrorType.NA),
        "0,1": "Alpha",
        "1,1": "",
        "2,1": new SpreadsheetError(ErrorType.DIV0),
        "3,1": "beta",
        "0,2": "hello",
        "1,2": 42,
        "2,2": true,
        "3,2": new SpreadsheetError(ErrorType.VALUE),
      };
      const context = makeContext(cells);

      let result = evaluate(parse(tokenize("CHAR(A1:A4)")), context);
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      let values = unwrapMatrix(result.values);
      expect(values[0][0]).toBe("A");
      expect(values[1][0]).toBe("B");
      expect(values[2][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[2][0] as SpreadsheetError).type).toBe(ErrorType.VALUE);
      expect(values[3][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[3][0] as SpreadsheetError).type).toBe(ErrorType.NA);

      result = evaluate(parse(tokenize("CODE(B1:B4)")), context);
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      values = unwrapMatrix(result.values);
      expect(values[0][0]).toBe(65);
      expect(values[1][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[1][0] as SpreadsheetError).type).toBe(ErrorType.VALUE);
      expect(values[2][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[2][0] as SpreadsheetError).type).toBe(ErrorType.DIV0);
      expect(values[3][0]).toBe(98);

      result = evaluate(parse(tokenize("T(C1:C4)")), context);
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      values = unwrapMatrix(result.values);
      expect(values[0][0]).toBe("hello");
      expect(values[1][0]).toBe("");
      expect(values[2][0]).toBe("");
      expect(values[3][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[3][0] as SpreadsheetError).type).toBe(ErrorType.VALUE);
    });

    it("lifts ROMAN and ARABIC over arrays with per-cell validation", () => {
      const cells = {
        "0,0": 499,
        "1,0": 499,
        "2,0": 499,
        "3,0": 9,
        "0,1": 0,
        "1,1": 4,
        "2,1": 5,
        "3,1": true,
        "0,2": "mxmvii",
        "1,2": "ID",
        "2,2": "oops",
        "3,2": "-MMXI",
      };
      const context = makeContext(cells);

      let result = evaluate(parse(tokenize("ROMAN(A1:A4,B1:B4)")), context);
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      let values = unwrapMatrix(result.values);
      expect(values[0][0]).toBe("CDXCIX");
      expect(values[1][0]).toBe("ID");
      expect(values[2][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[2][0] as SpreadsheetError).type).toBe(ErrorType.VALUE);
      expect(values[3][0]).toBe("IX");

      result = evaluate(parse(tokenize("ARABIC(C1:C4)")), context);
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      values = unwrapMatrix(result.values);
      expect(values[0][0]).toBe(1997);
      expect(values[1][0]).toBe(499);
      expect(values[2][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[2][0] as SpreadsheetError).type).toBe(ErrorType.VALUE);
      expect(values[3][0]).toBe(-2011);
    });

    it("keeps CONCAT scalar while flattening array inputs in row-major order", () => {
      const cells = {
        "0,0": "a1",
        "0,1": "b1",
        "1,0": "a2",
        "1,1": "b2",
      };

      const result = evaluate(parse(tokenize('CONCAT(A1:B2,"!")')), makeContext(cells));
      expect(isArrayValue(result)).toBe(false);
      expect(result).toBe("a1b1a2b2!");
    });

    it("lifts FIND and EXACT over arrays, including array start positions", () => {
      const cells = {
        "0,0": "apple",
        "1,0": "Apple",
        "2,0": "pear",
        "0,1": "apple",
        "1,1": "APPLE",
        "2,1": "pear",
        "0,2": "cocoa",
        "1,2": "cocoa",
        "2,2": "cocoa",
        "0,3": 1,
        "1,3": 3,
        "2,3": 5,
        "0,4": "Ap",
        "1,4": "co",
      };
      const context = makeContext(cells);

      const findResult = evaluate(parse(tokenize("FIND(E1,A1:A3)")), context);
      expect(isArrayValue(findResult)).toBe(true);
      if (!isArrayValue(findResult)) {
        throw new Error("Expected a computed array result");
      }
      const findValues = unwrapMatrix(findResult.values);
      expect(findValues[0][0]).toBeInstanceOf(SpreadsheetError);
      expect((findValues[0][0] as SpreadsheetError).type).toBe(ErrorType.VALUE);
      expect(findValues[1][0]).toBe(1);
      expect(findValues[2][0]).toBeInstanceOf(SpreadsheetError);
      expect((findValues[2][0] as SpreadsheetError).type).toBe(ErrorType.VALUE);

      const searchWithStartResult = evaluate(
        parse(tokenize("SEARCH(E2,C1:C3,D1:D3)")),
        context,
      );
      expect(isArrayValue(searchWithStartResult)).toBe(true);
      if (!isArrayValue(searchWithStartResult)) {
        throw new Error("Expected a computed array result");
      }
      const searchWithStartValues = unwrapMatrix(searchWithStartResult.values);
      expect(searchWithStartValues[0][0]).toBe(1);
      expect(searchWithStartValues[1][0]).toBe(3);
      expect(searchWithStartValues[2][0]).toBeInstanceOf(SpreadsheetError);
      expect((searchWithStartValues[2][0] as SpreadsheetError).type).toBe(ErrorType.VALUE);

      const exactResult = evaluate(parse(tokenize("EXACT(A1:A3,B1:B3)")), context);
      expect(isArrayValue(exactResult)).toBe(true);
      if (!isArrayValue(exactResult)) {
        throw new Error("Expected a computed array result");
      }
      expect(unwrapMatrix(exactResult.values)).toEqual([
        [true],
        [false],
        [true],
      ]);
    });

    it("returns #VALUE! for mismatched lifted text helper shapes", () => {
      const cells = {
        "0,0": "ap",
        "1,0": "be",
        "0,1": "apple",
        "1,1": "berry",
        "2,1": "citrus",
      };

      let result = evaluate(parse(tokenize("SEARCH(A1:A2,B1:B3)")), makeContext(cells));
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);

      result = evaluate(parse(tokenize("LEFT(B1:B3,A1:A2)")), makeContext(cells));
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);

      result = evaluate(parse(tokenize("ROMAN(A1:A2,B1:B3)")), makeContext(cells));
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);
    });

    it("lifts information predicates over arrays without propagating cell errors", () => {
      const cells = {
        "0,0": 7,
        "1,0": "hello",
        "2,0": null,
        "3,0": new SpreadsheetError(ErrorType.NA),
        "4,0": new SpreadsheetError(ErrorType.VALUE),
      };
      const context = makeContext(cells);

      const expectLiftedArray = (formula: string, expected: Array<Array<CellValue | number>>) => {
        const result = evaluate(parse(tokenize(formula)), context);
        expect(isArrayValue(result)).toBe(true);
        if (!isArrayValue(result)) {
          throw new Error("Expected a computed array result");
        }
        expect(unwrapMatrix(result.values)).toEqual(expected);
      };

      expectLiftedArray("ISNUMBER(A1:A5)", [[true], [false], [false], [false], [false]]);
      expectLiftedArray("ISTEXT(A1:A5)", [[false], [true], [false], [false], [false]]);
      expectLiftedArray("ISBLANK(A1:A5)", [[false], [false], [true], [false], [false]]);
      expectLiftedArray("ISERROR(A1:A5)", [[false], [false], [false], [true], [true]]);
      expectLiftedArray("ISERR(A1:A5)", [[false], [false], [false], [false], [true]]);
      expectLiftedArray("ISNA(A1:A5)", [[false], [false], [false], [true], [false]]);
    });

    it("lifts ERROR.TYPE, ISLOGICAL, and ISNONTEXT over arrays", () => {
      const cells = {
        "0,0": true,
        "1,0": "hello",
        "2,0": new SpreadsheetError(ErrorType.DIV0),
        "3,0": new SpreadsheetError(ErrorType.NA),
      };
      const context = makeContext(cells);

      const expectLiftedArray = (formula: string, expected: Array<Array<CellValue | number>>) => {
        const result = evaluate(parse(tokenize(formula)), context);
        expect(isArrayValue(result)).toBe(true);
        if (!isArrayValue(result)) {
          throw new Error("Expected a computed array result");
        }
        expect(unwrapMatrix(result.values)).toEqual(expected);
      };

      expectLiftedArray("ISLOGICAL(A1:A4)", [[true], [false], [false], [false]]);
      expectLiftedArray("ISNONTEXT(A1:A4)", [[true], [false], [true], [true]]);

      const errorTypeResult = evaluate(parse(tokenize("ERROR.TYPE(A1:A4)")), context);
      expect(isArrayValue(errorTypeResult)).toBe(true);
      if (!isArrayValue(errorTypeResult)) {
        throw new Error("Expected a computed array result");
      }
      const values = unwrapMatrix(errorTypeResult.values);
      expect(values[0][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[0][0] as SpreadsheetError).type).toBe(ErrorType.NA);
      expect(values[1][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[1][0] as SpreadsheetError).type).toBe(ErrorType.NA);
      expect(values[2][0]).toBe(2);
      expect(values[3][0]).toBe(7);
    });

    it("lifts ISEVEN and ISODD over arrays with per-cell coercion", () => {
      const cells = {
        "0,0": 2.5,
        "1,0": -1,
        "2,0": 0,
        "3,0": "hello",
        "4,0": new SpreadsheetError(ErrorType.NA),
      };
      const context = makeContext(cells);

      let result = evaluate(parse(tokenize("ISEVEN(A1:A5)")), context);
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      let values = unwrapMatrix(result.values);
      expect(values[0][0]).toBe(true);
      expect(values[1][0]).toBe(false);
      expect(values[2][0]).toBe(true);
      expect(values[3][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[3][0] as SpreadsheetError).type).toBe(ErrorType.VALUE);
      expect(values[4][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[4][0] as SpreadsheetError).type).toBe(ErrorType.NA);

      result = evaluate(parse(tokenize("ISODD(A1:A5)")), context);
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      values = unwrapMatrix(result.values);
      expect(values[0][0]).toBe(false);
      expect(values[1][0]).toBe(true);
      expect(values[2][0]).toBe(false);
      expect(values[3][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[3][0] as SpreadsheetError).type).toBe(ErrorType.VALUE);
      expect(values[4][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[4][0] as SpreadsheetError).type).toBe(ErrorType.NA);
    });

    it("lifts IF over array conditions and preserves per-cell branch choice", () => {
      const cells = {
        "0,0": 1,
        "1,0": 0,
        "2,0": 2,
        "0,1": 10,
        "1,1": new SpreadsheetError(ErrorType.VALUE),
        "2,1": 30,
        "0,2": new SpreadsheetError(ErrorType.NA),
        "1,2": 200,
        "2,2": new SpreadsheetError(ErrorType.DIV0),
      };
      const context = makeContext(cells);

      const ifResult = evaluate(parse(tokenize("IF(A1:A3>0,B1:B3,C1:C3)")), context);
      expect(isArrayValue(ifResult)).toBe(true);
      if (!isArrayValue(ifResult)) {
        throw new Error("Expected a computed array result");
      }
      expect(unwrapMatrix(ifResult.values)).toEqual([
        [10],
        [200],
        [30],
      ]);

      const ifDefaultFalseResult = evaluate(parse(tokenize("IF(A1:A3>0,B1:B3)")), context);
      expect(isArrayValue(ifDefaultFalseResult)).toBe(true);
      if (!isArrayValue(ifDefaultFalseResult)) {
        throw new Error("Expected a computed array result");
      }
      expect(unwrapMatrix(ifDefaultFalseResult.values)).toEqual([
        [10],
        [false],
        [30],
      ]);
    });

    it("lifts IFERROR and IFNA over arrays with per-cell error handling", () => {
      const cells = {
        "0,0": "1.5",
        "1,0": "oops",
        "2,0": "3",
        "0,1": new SpreadsheetError(ErrorType.NA),
        "1,1": 200,
        "2,1": new SpreadsheetError(ErrorType.DIV0),
        "0,2": new SpreadsheetError(ErrorType.NA),
        "1,2": new SpreadsheetError(ErrorType.VALUE),
        "2,2": 7,
        "0,3": 100,
        "1,3": 200,
        "2,3": new SpreadsheetError(ErrorType.DIV0),
      };
      const context = makeContext(cells);

      const ifErrorResult = evaluate(parse(tokenize("IFERROR(VALUE(A1:A3),B1:B3)")), context);
      expect(isArrayValue(ifErrorResult)).toBe(true);
      if (!isArrayValue(ifErrorResult)) {
        throw new Error("Expected a computed array result");
      }
      expect(unwrapMatrix(ifErrorResult.values)).toEqual([
        [1.5],
        [200],
        [3],
      ]);

      const ifNaResult = evaluate(parse(tokenize("IFNA(C1:C3,D1:D3)")), context);
      expect(isArrayValue(ifNaResult)).toBe(true);
      if (!isArrayValue(ifNaResult)) {
        throw new Error("Expected a computed array result");
      }
      const ifNaValues = unwrapMatrix(ifNaResult.values);
      expect(ifNaValues[0][0]).toBe(100);
      expect(ifNaValues[1][0]).toBeInstanceOf(SpreadsheetError);
      expect((ifNaValues[1][0] as SpreadsheetError).type).toBe(ErrorType.VALUE);
      expect(ifNaValues[2][0]).toBe(7);
    });

    it("lifts NOT over arrays and preserves per-cell errors", () => {
      const cells = {
        "0,0": 0,
        "1,0": 1,
        "2,0": null,
        "3,0": new SpreadsheetError(ErrorType.NA),
      };

      const result = evaluate(parse(tokenize("NOT(A1:A4)")), makeContext(cells));
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }

      const values = unwrapMatrix(result.values);
      expect(values[0][0]).toBe(true);
      expect(values[1][0]).toBe(false);
      expect(values[2][0]).toBe(true);
      expect(values[3][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[3][0] as SpreadsheetError).type).toBe(ErrorType.NA);
    });

    it("lifts IFS over array conditions with per-cell matching", () => {
      const cells = {
        "0,0": 1,
        "1,0": 0,
        "2,0": 0,
        "0,1": 10,
        "1,1": 20,
        "2,1": 30,
        "0,2": new SpreadsheetError(ErrorType.NA),
        "1,2": 1,
        "2,2": 0,
        "0,3": 100,
        "1,3": new SpreadsheetError(ErrorType.DIV0),
        "2,3": 300,
        "0,4": 1000,
        "1,4": 2000,
        "2,4": 3000,
      };

      const result = evaluate(
        parse(tokenize("IFS(A1:A3>0,B1:B3,C1:C3>0,D1:D3,TRUE,E1:E3)")),
        makeContext(cells),
      );
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }

      const values = unwrapMatrix(result.values);
      expect(values[0][0]).toBe(10);
      expect(values[1][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[1][0] as SpreadsheetError).type).toBe(ErrorType.DIV0);
      expect(values[2][0]).toBe(3000);
    });

    it("lifts SWITCH over array expressions and cases with per-cell matching", () => {
      const cells = {
        "0,0": "a",
        "1,0": "b",
        "2,0": "c",
        "3,0": "d",
        "0,1": "a",
        "1,1": "x",
        "2,1": "z",
        "3,1": "w",
        "0,2": 10,
        "1,2": 20,
        "2,2": 30,
        "3,2": 40,
        "0,3": new SpreadsheetError(ErrorType.NA),
        "1,3": "b",
        "2,3": "c",
        "3,3": "q",
        "0,4": 100,
        "1,4": new SpreadsheetError(ErrorType.DIV0),
        "2,4": 300,
        "3,4": 400,
        "0,5": 1000,
        "1,5": 2000,
        "2,5": 3000,
        "3,5": 4000,
      };

      const result = evaluate(
        parse(tokenize("SWITCH(A1:A4,B1:B4,C1:C4,D1:D4,E1:E4,F1:F4)")),
        makeContext(cells),
      );
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }

      const values = unwrapMatrix(result.values);
      expect(values[0][0]).toBe(10);
      expect(values[1][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[1][0] as SpreadsheetError).type).toBe(ErrorType.DIV0);
      expect(values[2][0]).toBe(300);
      expect(values[3][0]).toBe(4000);
    });

    it("returns #VALUE! for mismatched lifted logical helper shapes", () => {
      const cells = {
        "0,0": 1,
        "1,0": 0,
        "2,0": 2,
        "0,1": 10,
        "1,1": 20,
      };

      let result = evaluate(parse(tokenize("IF(A1:A3>0,B1:B2,0)")), makeContext(cells));
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);

      result = evaluate(parse(tokenize("IFERROR(A1:A3,B1:B2)")), makeContext(cells));
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);

      result = evaluate(parse(tokenize("IFS(A1:A3>0,B1:B2,TRUE,0)")), makeContext(cells));
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);

      result = evaluate(parse(tokenize("SWITCH(A1:A3,B1:B2,1,0)")), makeContext(cells));
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);
    });

    it("lifts unary math helpers over arrays", () => {
      const cells = {
        "0,0": -5.4,
        "1,0": 3.14159,
        "2,0": 31415.92654,
        "0,1": 0,
        "1,1": 2,
        "2,1": -2,
      };
      const context = makeContext(cells);

      const expectLiftedArray = (formula: string, expected: Array<Array<CellValue | number>>) => {
        const result = evaluate(parse(tokenize(formula)), context);
        expect(isArrayValue(result)).toBe(true);
        if (!isArrayValue(result)) {
          throw new Error("Expected a computed array result");
        }
        expect(unwrapMatrix(result.values)).toEqual(expected);
      };

      expectLiftedArray("ABS(A1:A3)", [[5.4], [3.14159], [31415.92654]]);
      expectLiftedArray("INT(A1:A3)", [[-6], [3], [31415]]);
      expectLiftedArray("ROUND(A1:A3,B1:B3)", [[-5], [3.14], [31400]]);
      expectLiftedArray("ROUNDDOWN(A1:A3,B1:B3)", [[-5], [3.14], [31400]]);
      expectLiftedArray("ROUNDUP(A1:A3,B1:B3)", [[-6], [3.15], [31500]]);
      expectLiftedArray("TRUNC(A1:A3,B1:B3)", [[-5], [3.14], [31400]]);
    });

    it("lifts unary approx-number math helpers over arrays and preserves per-cell NUM errors", () => {
      const cells = {
        "0,0": 4,
        "1,0": 9,
        "2,0": -1,
        "3,0": 0,
        "0,1": 0,
        "1,1": 180,
        "2,1": -90,
        "3,1": 360,
        "0,2": 0,
        "1,2": Math.PI,
        "2,2": -Math.PI / 2,
        "3,2": 2 * Math.PI,
      };
      const context = makeContext(cells);

      const sqrtResult = evaluate(parse(tokenize("SQRT(A1:A4)")), context);
      expect(isArrayValue(sqrtResult)).toBe(true);
      if (!isArrayValue(sqrtResult)) {
        throw new Error("Expected a computed array result");
      }
      let values = unwrapMatrix(sqrtResult.values);
      expect(values[0][0]).toBe(2);
      expect(values[1][0]).toBe(3);
      expect(values[2][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[2][0] as SpreadsheetError).type).toBe(ErrorType.NUM);
      expect(values[3][0]).toBe(0);

      const sqrtPiResult = evaluate(parse(tokenize("SQRTPI(A1:A4)")), context);
      expect(isArrayValue(sqrtPiResult)).toBe(true);
      if (!isArrayValue(sqrtPiResult)) {
        throw new Error("Expected a computed array result");
      }
      values = unwrapMatrix(sqrtPiResult.values);
      expect(values[0][0]).toBeCloseTo(Math.sqrt(4 * Math.PI));
      expect(values[1][0]).toBeCloseTo(Math.sqrt(9 * Math.PI));
      expect(values[2][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[2][0] as SpreadsheetError).type).toBe(ErrorType.NUM);
      expect(values[3][0]).toBe(0);

      const signResult = evaluate(parse(tokenize("SIGN(A1:A4)")), context);
      expect(isArrayValue(signResult)).toBe(true);
      if (!isArrayValue(signResult)) {
        throw new Error("Expected a computed array result");
      }
      expect(unwrapMatrix(signResult.values)).toEqual([[1], [1], [-1], [0]]);

      const expResult = evaluate(parse(tokenize("EXP(A1:A4)")), context);
      expect(isArrayValue(expResult)).toBe(true);
      if (!isArrayValue(expResult)) {
        throw new Error("Expected a computed array result");
      }
      values = unwrapMatrix(expResult.values);
      expect(values[0][0]).toBeCloseTo(Math.exp(4));
      expect(values[1][0]).toBeCloseTo(Math.exp(9));
      expect(values[2][0]).toBeCloseTo(Math.exp(-1));
      expect(values[3][0]).toBeCloseTo(1);

      const lnResult = evaluate(parse(tokenize("LN(A1:A4)")), context);
      expect(isArrayValue(lnResult)).toBe(true);
      if (!isArrayValue(lnResult)) {
        throw new Error("Expected a computed array result");
      }
      values = unwrapMatrix(lnResult.values);
      expect(values[0][0]).toBeCloseTo(Math.log(4));
      expect(values[1][0]).toBeCloseTo(Math.log(9));
      expect(values[2][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[2][0] as SpreadsheetError).type).toBe(ErrorType.NUM);
      expect(values[3][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[3][0] as SpreadsheetError).type).toBe(ErrorType.NUM);

      const log10Result = evaluate(parse(tokenize("LOG10(A1:A4)")), context);
      expect(isArrayValue(log10Result)).toBe(true);
      if (!isArrayValue(log10Result)) {
        throw new Error("Expected a computed array result");
      }
      values = unwrapMatrix(log10Result.values);
      expect(values[0][0]).toBeCloseTo(Math.log10(4));
      expect(values[1][0]).toBeCloseTo(Math.log10(9));
      expect(values[2][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[2][0] as SpreadsheetError).type).toBe(ErrorType.NUM);
      expect(values[3][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[3][0] as SpreadsheetError).type).toBe(ErrorType.NUM);

      const radiansResult = evaluate(parse(tokenize("RADIANS(B1:B4)")), context);
      expect(isArrayValue(radiansResult)).toBe(true);
      if (!isArrayValue(radiansResult)) {
        throw new Error("Expected a computed array result");
      }
      values = unwrapMatrix(radiansResult.values);
      expect(values[0][0]).toBeCloseTo(0);
      expect(values[1][0]).toBeCloseTo(Math.PI);
      expect(values[2][0]).toBeCloseTo(-Math.PI / 2);
      expect(values[3][0]).toBeCloseTo(2 * Math.PI);

      const degreesResult = evaluate(parse(tokenize("DEGREES(C1:C4)")), context);
      expect(isArrayValue(degreesResult)).toBe(true);
      if (!isArrayValue(degreesResult)) {
        throw new Error("Expected a computed array result");
      }
      values = unwrapMatrix(degreesResult.values);
      expect(values[0][0]).toBeCloseTo(0);
      expect(values[1][0]).toBeCloseTo(180);
      expect(values[2][0]).toBeCloseTo(-90);
      expect(values[3][0]).toBeCloseTo(360);
    });

    it("lifts binary math helpers over arrays and preserves per-cell errors", () => {
      const cells = {
        "0,0": 8,
        "1,0": 1000,
        "2,0": 10,
        "3,0": 16,
        "0,1": 2,
        "1,1": 10,
        "2,1": 1,
        "3,1": 0,
        "0,2": 10,
        "1,2": 100,
        "2,2": -10,
        "3,2": 1000,
        "0,3": 10,
        "1,3": -10,
        "2,3": 5,
        "3,3": 7,
        "0,4": 3,
        "1,4": 3,
        "2,4": 0,
        "3,4": -4,
        "0,5": 2,
        "1,5": 3,
        "2,5": 4,
        "3,5": 5,
        "0,6": 2,
        "1,6": 3,
        "2,6": 0.5,
        "3,6": 2,
        "0,7": 5,
        "1,7": -10,
        "2,7": 9,
        "3,7": 1,
        "0,8": 2,
        "1,8": 3,
        "2,8": 0,
        "3,8": -4,
      };
      const context = makeContext(cells);

      const getLiftedValues = (formula: string) => {
        const result = evaluate(parse(tokenize(formula)), context);
        expect(isArrayValue(result)).toBe(true);
        if (!isArrayValue(result)) {
          throw new Error("Expected a computed array result");
        }
        return unwrapMatrix(result.values);
      };

      let values = getLiftedValues("LOG(A1:A4,B1:B4)");
      expect(values[0][0]).toBeCloseTo(3);
      expect(values[1][0]).toBeCloseTo(3);
      expect(values[2][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[2][0] as SpreadsheetError).type).toBe(ErrorType.DIV0);
      expect(values[3][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[3][0] as SpreadsheetError).type).toBe(ErrorType.NUM);

      values = getLiftedValues("LOG(C1:C4)");
      expect(values[0][0]).toBeCloseTo(1);
      expect(values[1][0]).toBeCloseTo(2);
      expect(values[2][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[2][0] as SpreadsheetError).type).toBe(ErrorType.NUM);
      expect(values[3][0]).toBeCloseTo(3);

      values = getLiftedValues("MOD(D1:D4,E1:E4)");
      expect(values[0][0]).toBe(1);
      expect(values[1][0]).toBe(2);
      expect(values[2][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[2][0] as SpreadsheetError).type).toBe(ErrorType.DIV0);
      expect(values[3][0]).toBe(-1);

      values = getLiftedValues("POWER(F1:F4,2)");
      expect(values).toEqual([[4], [9], [16], [25]]);

      values = getLiftedValues("POWER(F1:F4,G1:G4)");
      expect(values[0][0]).toBe(4);
      expect(values[1][0]).toBe(27);
      expect(values[2][0]).toBe(2);
      expect(values[3][0]).toBe(25);

      values = getLiftedValues("QUOTIENT(H1:H4,I1:I4)");
      expect(values[0][0]).toBe(2);
      expect(values[1][0]).toBe(-3);
      expect(values[2][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[2][0] as SpreadsheetError).type).toBe(ErrorType.DIV0);
      expect(values[3][0]).toBe(0);
    });

    it("lifts discrete math helpers over arrays and preserves per-cell errors", () => {
      vi.spyOn(Math, "random")
        .mockReturnValueOnce(0)
        .mockReturnValueOnce(0.5)
        .mockReturnValueOnce(0.999999);

      const cells = {
        "0,0": 3,
        "1,0": -1,
        "2,0": 4,
        "3,0": 0.5,
        "0,1": 1,
        "1,1": 2,
        "2,1": 1,
        "3,1": -1,
        "0,2": 5,
        "1,2": 7,
        "2,2": 8,
        "0,3": 3,
        "1,3": 2,
        "2,3": -1,
        "0,4": 1,
        "1,4": 3,
        "2,4": 5,
        "0,5": 1,
        "1,5": 4,
        "2,5": 4,
        "0,6": 1.2,
        "1,6": 1.2,
        "2,6": 4.2,
        "0,7": 3.8,
        "1,7": 3.8,
        "2,7": 5.8,
      };
      const context = makeContext(cells);

      const getLiftedValues = (formula: string) => {
        const result = evaluate(parse(tokenize(formula)), context);
        expect(isArrayValue(result)).toBe(true);
        if (!isArrayValue(result)) {
          throw new Error("Expected a computed array result");
        }
        return unwrapMatrix(result.values);
      };

      let values = getLiftedValues("EVEN(A1:A4)");
      expect(values).toEqual([[4], [-2], [4], [2]]);

      values = getLiftedValues("FACT(A1:A4)");
      expect(values[0][0]).toBe(6);
      expect(values[1][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[1][0] as SpreadsheetError).type).toBe(ErrorType.NUM);
      expect(values[2][0]).toBe(24);
      expect(values[3][0]).toBe(1);

      values = getLiftedValues("COMBIN(A1:A4,B1:B4)");
      expect(values[0][0]).toBe(3);
      expect(values[1][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[1][0] as SpreadsheetError).type).toBe(ErrorType.NUM);
      expect(values[2][0]).toBe(4);
      expect(values[3][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[3][0] as SpreadsheetError).type).toBe(ErrorType.NUM);

      values = getLiftedValues("BITAND(C1:C3,D1:D3)");
      expect(values[0][0]).toBe(1);
      expect(values[1][0]).toBe(2);
      expect(values[2][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[2][0] as SpreadsheetError).type).toBe(ErrorType.NUM);

      values = getLiftedValues("DELTA(E1:E3,F1:F3)");
      expect(values).toEqual([[1], [0], [0]]);

      values = getLiftedValues("RANDBETWEEN(G1:G3,H1:H3)");
      expect(values).toEqual([[2], [3], [5]]);
    });

    it("lifts ATAN2 and significance-rounding math helpers over arrays and preserves per-cell errors", () => {
      const cells = {
        "0,0": 1,
        "1,0": -1,
        "2,0": 0,
        "3,0": 2,
        "0,1": 0,
        "1,1": -1,
        "2,1": 0,
        "3,1": 2,
        "0,2": 2.5,
        "1,2": -2.5,
        "2,2": 0,
        "3,2": 3.5,
        "0,3": 2,
        "1,3": 2,
        "2,3": 5,
        "3,3": -2,
        "0,4": -5.5,
        "1,4": -5.5,
        "2,4": 4.2,
        "3,4": 0,
        "0,5": 2,
        "1,5": 2,
        "2,5": -2,
        "3,5": 5,
        "0,6": -1,
        "1,6": 0,
        "2,6": 0,
        "3,6": 0,
        "0,7": -4.3,
        "1,7": 4.3,
        "2,7": 0,
        "3,7": 7.1,
        "0,8": -2,
        "1,8": 2,
        "2,8": 5,
        "3,8": 0.5,
        "0,9": 1.3,
        "1,9": -1.3,
        "2,9": 0,
        "3,9": 5,
        "0,10": 0.2,
        "1,10": -0.2,
        "2,10": 2,
        "3,10": -2,
      };
      const context = makeContext(cells);

      const getLiftedValues = (formula: string) => {
        const result = evaluate(parse(tokenize(formula)), context);
        expect(isArrayValue(result)).toBe(true);
        if (!isArrayValue(result)) {
          throw new Error("Expected a computed array result");
        }
        return unwrapMatrix(result.values);
      };

      let values = getLiftedValues("ATAN2(A1:A4,B1:B4)");
      expect(values[0][0]).toBeCloseTo(0);
      expect(values[1][0]).toBeCloseTo((-3 * Math.PI) / 4);
      expect(values[2][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[2][0] as SpreadsheetError).type).toBe(ErrorType.DIV0);
      expect(values[3][0]).toBeCloseTo(Math.PI / 4);

      values = getLiftedValues("CEILING(C1:C4,D1:D4)");
      expect(values[0][0]).toBe(4);
      expect(values[1][0]).toBe(-2);
      expect(values[2][0]).toBe(0);
      expect(values[3][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[3][0] as SpreadsheetError).type).toBe(ErrorType.NUM);

      values = getLiftedValues("FLOOR(C1:C4,D1:D4)");
      expect(values[0][0]).toBe(2);
      expect(values[1][0]).toBe(-4);
      expect(values[2][0]).toBe(0);
      expect(values[3][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[3][0] as SpreadsheetError).type).toBe(ErrorType.NUM);

      values = getLiftedValues("CEILING.MATH(E1:E4,F1:F4,G1:G4)");
      expect(values).toEqual([[-6], [-4], [6], [0]]);

      values = getLiftedValues("FLOOR.MATH(E1:E4,F1:F4,G1:G4)");
      expect(values).toEqual([[-4], [-6], [4], [0]]);

      values = getLiftedValues("CEILING.PRECISE(H1:H4,I1:I4)");
      expect(values).toEqual([[-4], [6], [0], [7.5]]);

      values = getLiftedValues("ISO.CEILING(H1:H4)");
      expect(values).toEqual([[-4], [5], [0], [8]]);

      values = getLiftedValues("FLOOR.PRECISE(H1:H4,I1:I4)");
      expect(values).toEqual([[-6], [4], [0], [7]]);

      values = getLiftedValues("MROUND(J1:J4,K1:K4)");
      expect(values[0][0]).toBeCloseTo(1.4);
      expect(values[1][0]).toBeCloseTo(-1.4);
      expect(values[2][0]).toBe(0);
      expect(values[3][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[3][0] as SpreadsheetError).type).toBe(ErrorType.NUM);
    });

    it("lifts unary trig helpers over arrays and preserves per-cell NUM and DIV0 errors", () => {
      const cells = {
        "0,0": 0,
        "1,0": Math.PI / 6,
        "2,0": Math.PI / 4,
        "3,0": -Math.PI / 4,
        "0,1": 0,
        "1,1": Math.PI / 4,
        "2,1": -Math.PI / 4,
        "3,1": Math.PI,
        "0,2": -1,
        "1,2": -0.5,
        "2,2": 0.5,
        "3,2": 2,
        "0,3": -2,
        "1,3": -0.5,
        "2,3": 0.5,
        "3,3": 2,
        "0,4": Math.PI / 2,
        "1,4": Math.PI / 6,
        "2,4": Math.PI,
        "3,4": -Math.PI / 2,
        "0,5": 0,
        "1,5": Math.PI / 3,
        "2,5": Math.PI / 2,
        "3,5": Math.PI,
        "0,6": 1,
        "1,6": 2,
        "2,6": 0.5,
        "3,6": 3,
        "0,7": -0.5,
        "1,7": 0,
        "2,7": 0.5,
        "3,7": 1,
        "0,8": 2,
        "1,8": 0,
        "2,8": 1.5,
        "3,8": -2,
      };
      const context = makeContext(cells);

      const getLiftedValues = (formula: string) => {
        const result = evaluate(parse(tokenize(formula)), context);
        expect(isArrayValue(result)).toBe(true);
        if (!isArrayValue(result)) {
          throw new Error("Expected a computed array result");
        }
        return unwrapMatrix(result.values);
      };

      let values = getLiftedValues("SIN(A1:A4)");
      expect(values[0][0]).toBeCloseTo(0);
      expect(values[1][0]).toBeCloseTo(0.5);
      expect(values[2][0]).toBeCloseTo(Math.SQRT1_2);
      expect(values[3][0]).toBeCloseTo(-Math.SQRT1_2);

      values = getLiftedValues("COS(A1:A4)");
      expect(values[0][0]).toBeCloseTo(1);
      expect(values[1][0]).toBeCloseTo(Math.sqrt(3) / 2);
      expect(values[2][0]).toBeCloseTo(Math.SQRT1_2);
      expect(values[3][0]).toBeCloseTo(Math.SQRT1_2);

      values = getLiftedValues("TAN(B1:B4)");
      expect(values[0][0]).toBeCloseTo(0);
      expect(values[1][0]).toBeCloseTo(1);
      expect(values[2][0]).toBeCloseTo(-1);
      expect(values[3][0]).toBeCloseTo(0);

      values = getLiftedValues("ACOS(C1:C4)");
      expect(values[0][0]).toBeCloseTo(Math.PI);
      expect(values[1][0]).toBeCloseTo((2 * Math.PI) / 3);
      expect(values[2][0]).toBeCloseTo(Math.PI / 3);
      expect(values[3][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[3][0] as SpreadsheetError).type).toBe(ErrorType.NUM);

      values = getLiftedValues("ASIN(C1:C4)");
      expect(values[0][0]).toBeCloseTo(-Math.PI / 2);
      expect(values[1][0]).toBeCloseTo(-Math.PI / 6);
      expect(values[2][0]).toBeCloseTo(Math.PI / 6);
      expect(values[3][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[3][0] as SpreadsheetError).type).toBe(ErrorType.NUM);

      values = getLiftedValues("ATAN(D1:D4)");
      expect(values[0][0]).toBeCloseTo(Math.atan(-2));
      expect(values[1][0]).toBeCloseTo(Math.atan(-0.5));
      expect(values[2][0]).toBeCloseTo(Math.atan(0.5));
      expect(values[3][0]).toBeCloseTo(Math.atan(2));

      values = getLiftedValues("ACOT(D1:D4)");
      expect(values[0][0]).toBeCloseTo(Math.atan2(1, -2));
      expect(values[1][0]).toBeCloseTo(Math.atan2(1, -0.5));
      expect(values[2][0]).toBeCloseTo(Math.atan2(1, 0.5));
      expect(values[3][0]).toBeCloseTo(Math.atan2(1, 2));

      values = getLiftedValues("SINH(D1:D4)");
      expect(values[0][0]).toBeCloseTo(Math.sinh(-2));
      expect(values[1][0]).toBeCloseTo(Math.sinh(-0.5));
      expect(values[2][0]).toBeCloseTo(Math.sinh(0.5));
      expect(values[3][0]).toBeCloseTo(Math.sinh(2));

      values = getLiftedValues("COSH(D1:D4)");
      expect(values[0][0]).toBeCloseTo(Math.cosh(-2));
      expect(values[1][0]).toBeCloseTo(Math.cosh(-0.5));
      expect(values[2][0]).toBeCloseTo(Math.cosh(0.5));
      expect(values[3][0]).toBeCloseTo(Math.cosh(2));

      values = getLiftedValues("TANH(D1:D4)");
      expect(values[0][0]).toBeCloseTo(Math.tanh(-2));
      expect(values[1][0]).toBeCloseTo(Math.tanh(-0.5));
      expect(values[2][0]).toBeCloseTo(Math.tanh(0.5));
      expect(values[3][0]).toBeCloseTo(Math.tanh(2));

      values = getLiftedValues("ASINH(D1:D4)");
      expect(values[0][0]).toBeCloseTo(Math.asinh(-2));
      expect(values[1][0]).toBeCloseTo(Math.asinh(-0.5));
      expect(values[2][0]).toBeCloseTo(Math.asinh(0.5));
      expect(values[3][0]).toBeCloseTo(Math.asinh(2));

      values = getLiftedValues("COT(B1:B4)");
      expect(values[0][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[0][0] as SpreadsheetError).type).toBe(ErrorType.DIV0);
      expect(values[1][0]).toBeCloseTo(1);
      expect(values[2][0]).toBeCloseTo(-1);
      expect(values[3][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[3][0] as SpreadsheetError).type).toBe(ErrorType.DIV0);

      values = getLiftedValues("CSC(E1:E4)");
      expect(values[0][0]).toBeCloseTo(1);
      expect(values[1][0]).toBeCloseTo(2);
      expect(values[2][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[2][0] as SpreadsheetError).type).toBe(ErrorType.DIV0);
      expect(values[3][0]).toBeCloseTo(-1);

      values = getLiftedValues("SEC(F1:F4)");
      expect(values[0][0]).toBeCloseTo(1);
      expect(values[1][0]).toBeCloseTo(2);
      expect(values[2][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[2][0] as SpreadsheetError).type).toBe(ErrorType.DIV0);
      expect(values[3][0]).toBeCloseTo(-1);

      values = getLiftedValues("ACOSH(G1:G4)");
      expect(values[0][0]).toBeCloseTo(0);
      expect(values[1][0]).toBeCloseTo(Math.acosh(2));
      expect(values[2][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[2][0] as SpreadsheetError).type).toBe(ErrorType.NUM);
      expect(values[3][0]).toBeCloseTo(Math.acosh(3));

      values = getLiftedValues("ATANH(H1:H4)");
      expect(values[0][0]).toBeCloseTo(Math.atanh(-0.5));
      expect(values[1][0]).toBeCloseTo(0);
      expect(values[2][0]).toBeCloseTo(Math.atanh(0.5));
      expect(values[3][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[3][0] as SpreadsheetError).type).toBe(ErrorType.NUM);

      values = getLiftedValues("COTH(I1:I4)");
      expect(values[0][0]).toBeCloseTo(1 / Math.tanh(2));
      expect(values[1][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[1][0] as SpreadsheetError).type).toBe(ErrorType.DIV0);
      expect(values[2][0]).toBeCloseTo(1 / Math.tanh(1.5));
      expect(values[3][0]).toBeCloseTo(1 / Math.tanh(-2));

      values = getLiftedValues("CSCH(I1:I4)");
      expect(values[0][0]).toBeCloseTo(1 / Math.sinh(2));
      expect(values[1][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[1][0] as SpreadsheetError).type).toBe(ErrorType.DIV0);
      expect(values[2][0]).toBeCloseTo(1 / Math.sinh(1.5));
      expect(values[3][0]).toBeCloseTo(1 / Math.sinh(-2));

      values = getLiftedValues("SECH(I1:I4)");
      expect(values[0][0]).toBeCloseTo(1 / Math.cosh(2));
      expect(values[1][0]).toBeCloseTo(1);
      expect(values[2][0]).toBeCloseTo(1 / Math.cosh(1.5));
      expect(values[3][0]).toBeCloseTo(1 / Math.cosh(-2));

      values = getLiftedValues("ACOTH(I1:I4)");
      expect(values[0][0]).toBeCloseTo(Math.atanh(0.5));
      expect(values[1][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[1][0] as SpreadsheetError).type).toBe(ErrorType.NUM);
      expect(values[2][0]).toBeCloseTo(Math.atanh(1 / 1.5));
      expect(values[3][0]).toBeCloseTo(Math.atanh(-0.5));
    });

    it("returns #VALUE! for mismatched lifted math helper shapes", () => {
      const cells = {
        "0,0": 1.5,
        "1,0": 2.5,
        "2,0": 3.5,
        "0,1": 0,
        "1,1": 1,
      };

      const result = evaluate(parse(tokenize("ROUND(A1:A3,B1:B2)")), makeContext(cells));
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);

      const logResult = evaluate(parse(tokenize("LOG(A1:A3,B1:B2)")), makeContext(cells));
      expect(logResult).toBeInstanceOf(SpreadsheetError);
      expect((logResult as SpreadsheetError).type).toBe(ErrorType.VALUE);

      const atan2Result = evaluate(parse(tokenize("ATAN2(A1:A3,B1:B2)")), makeContext(cells));
      expect(atan2Result).toBeInstanceOf(SpreadsheetError);
      expect((atan2Result as SpreadsheetError).type).toBe(ErrorType.VALUE);

      const ceilingMathResult = evaluate(parse(tokenize("CEILING.MATH(A1:A3,B1:B2,1)")), makeContext(cells));
      expect(ceilingMathResult).toBeInstanceOf(SpreadsheetError);
      expect((ceilingMathResult as SpreadsheetError).type).toBe(ErrorType.VALUE);
    });

    it("lifts unary date helpers over arrays", () => {
      const cells = {
        "0,0": buildDateSerial(2024, 1, 2),
        "1,0": buildDateSerial(2025, 12, 31),
        "2,0": buildDateSerial(2026, 7, 4),
      };
      const context = makeContext(cells);

      const expectLiftedArray = (formula: string, expected: Array<Array<CellValue | number>>) => {
        const result = evaluate(parse(tokenize(formula)), context);
        expect(isArrayValue(result)).toBe(true);
        if (!isArrayValue(result)) {
          throw new Error("Expected a computed array result");
        }
        expect(unwrapMatrix(result.values)).toEqual(expected);
      };

      expectLiftedArray("YEAR(A1:A3)", [[2024], [2025], [2026]]);
      expectLiftedArray("MONTH(A1:A3)", [[1], [12], [7]]);
      expectLiftedArray("DAY(A1:A3)", [[2], [31], [4]]);
    });

    it("lifts unary conversion helpers over arrays and preserves per-cell parse errors", () => {
      const dateTimeSerial = buildDateSerial(2024, 1, 2) + buildTimeSerial(15, 4, 5);
      const cells = {
        "0,0": "1.5",
        "1,0": "2024-01-02 15:04:05",
        "2,0": "bad",
        "0,1": "2024-01-02 15:04:05",
        "1,1": "2024-02-29",
        "2,1": "15:04:05",
      };
      const context = makeContext(cells);

      const valueResult = evaluate(parse(tokenize("VALUE(A1:A3)")), context);
      expect(isArrayValue(valueResult)).toBe(true);
      if (!isArrayValue(valueResult)) {
        throw new Error("Expected a computed array result");
      }
      const valueValues = unwrapMatrix(valueResult.values);
      expect(valueValues[0][0]).toBe(1.5);
      expect(valueValues[1][0]).toBeCloseTo(dateTimeSerial);
      expect(valueValues[2][0]).toBeInstanceOf(SpreadsheetError);
      expect((valueValues[2][0] as SpreadsheetError).type).toBe(ErrorType.VALUE);

      const dateValueResult = evaluate(parse(tokenize("DATEVALUE(B1:B3)")), context);
      expect(isArrayValue(dateValueResult)).toBe(true);
      if (!isArrayValue(dateValueResult)) {
        throw new Error("Expected a computed array result");
      }
      const dateValueValues = unwrapMatrix(dateValueResult.values);
      expect(dateValueValues[0][0]).toBe(buildDateSerial(2024, 1, 2));
      expect(dateValueValues[1][0]).toBe(buildDateSerial(2024, 2, 29));
      expect(dateValueValues[2][0]).toBeInstanceOf(SpreadsheetError);
      expect((dateValueValues[2][0] as SpreadsheetError).type).toBe(ErrorType.VALUE);

      const timeValueResult = evaluate(parse(tokenize("TIMEVALUE(B1:B3)")), context);
      expect(isArrayValue(timeValueResult)).toBe(true);
      if (!isArrayValue(timeValueResult)) {
        throw new Error("Expected a computed array result");
      }
      const timeValueValues = unwrapMatrix(timeValueResult.values);
      expect(timeValueValues[0][0]).toBeCloseTo(buildTimeSerial(15, 4, 5));
      expect(timeValueValues[1][0]).toBe(0);
      expect(timeValueValues[2][0]).toBeCloseTo(buildTimeSerial(15, 4, 5));
    });

    it("lifts CONVERT over arrays and preserves per-cell unit validation", () => {
      const cells = {
        "0,0": 1,
        "1,0": 68,
        "2,0": 1,
        "3,0": 1,
        "0,1": "km",
        "1,1": "F",
        "2,1": "bogus",
        "3,1": 1,
        "0,2": "m",
        "1,2": "C",
        "2,2": "m",
        "3,2": "m",
      };

      const result = evaluate(parse(tokenize("CONVERT(A1:A4,B1:B4,C1:C4)")), makeContext(cells));
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }

      const values = unwrapMatrix(result.values);
      expect(values[0][0]).toBe(1000);
      expect(values[1][0]).toBeCloseTo(20, 12);
      expect(values[2][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[2][0] as SpreadsheetError).type).toBe(ErrorType.NA);
      expect(values[3][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[3][0] as SpreadsheetError).type).toBe(ErrorType.VALUE);
    });

    it("returns #VALUE! for mismatched lifted CONVERT shapes", () => {
      const cells = {
        "0,0": 1,
        "1,0": 68,
        "2,0": 1,
        "0,1": "km",
        "1,1": "F",
        "0,2": "m",
        "1,2": "C",
        "2,2": "m",
      };

      const result = evaluate(parse(tokenize("CONVERT(A1:A3,B1:B2,C1:C3)")), makeContext(cells));
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);
    });

    it("lifts NUMBERVALUE separators over arrays and preserves per-cell validation", () => {
      const cells = {
        "0,0": "1,5",
        "1,0": "2.500,25",
        "2,0": "3|250~5",
        "0,1": ",",
        "1,1": ",",
        "2,1": "~",
        "0,2": ".",
        "1,2": ".",
        "2,2": "~",
        "0,3": "1.5",
        "1,3": "2,500.25",
        "2,3": "bad",
      };

      let result = evaluate(
        parse(tokenize("NUMBERVALUE(A1:A3,B1:B3,C1:C3)")),
        makeContext(cells),
      );

      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }

      const values = unwrapMatrix(result.values);
      expect(values[0][0]).toBe(1.5);
      expect(values[1][0]).toBe(2500.25);
      expect(values[2][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[2][0] as SpreadsheetError).type).toBe(ErrorType.VALUE);

      result = evaluate(
        parse(tokenize("NUMBERVALUE(D1:D3)")),
        makeContext(cells),
      );

      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }

      const defaultValues = unwrapMatrix(result.values);
      expect(defaultValues[0][0]).toBe(1.5);
      expect(defaultValues[1][0]).toBe(2500.25);
      expect(defaultValues[2][0]).toBeInstanceOf(SpreadsheetError);
      expect((defaultValues[2][0] as SpreadsheetError).type).toBe(ErrorType.VALUE);
    });

    it("lifts math-special helpers over arrays and preserves per-cell errors", () => {
      const cells = {
        "0,0": 0,
        "1,0": 0.5,
        "2,0": 1,
        "0,1": 1,
        "1,1": 1.5,
        "2,1": 2,
        "0,2": 1,
        "1,2": 2,
        "2,2": -1,
        "3,2": "oops",
      };
      const context = makeContext(cells);

      let result = evaluate(parse(tokenize("ERF(A1:A3,B1:B3)")), context);
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      let values = unwrapMatrix(result.values);
      expect(values[0][0]).toBeCloseTo(0.8427007929497149, 12);
      expect(values[1][0]).toBeCloseTo(0.4456052686622643, 12);
      expect(values[2][0]).toBeCloseTo(0.15262147206923785, 12);

      result = evaluate(parse(tokenize("ERFC.PRECISE(A1:A3)")), context);
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      values = unwrapMatrix(result.values);
      expect(values[0][0]).toBeCloseTo(1, 12);
      expect(values[1][0]).toBeCloseTo(0.4795001221869535, 12);
      expect(values[2][0]).toBeCloseTo(0.1572992070502851, 12);

      result = evaluate(parse(tokenize("GAMMALN(C1:C4)")), context);
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      values = unwrapMatrix(result.values);
      expect(values[0][0]).toBeCloseTo(0, 12);
      expect(values[1][0]).toBeCloseTo(0, 12);
      expect(values[2][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[2][0] as SpreadsheetError).type).toBe(ErrorType.NUM);
      expect(values[3][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[3][0] as SpreadsheetError).type).toBe(ErrorType.VALUE);

      result = evaluate(parse(tokenize("GAMMALN.PRECISE(C1:C4)")), context);
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      values = unwrapMatrix(result.values);
      expect(values[0][0]).toBeCloseTo(0, 12);
      expect(values[1][0]).toBeCloseTo(0, 12);
      expect(values[2][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[2][0] as SpreadsheetError).type).toBe(ErrorType.NUM);
      expect(values[3][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[3][0] as SpreadsheetError).type).toBe(ErrorType.VALUE);
    });

    it("lifts date helpers over arrays while keeping holiday ranges aggregate", () => {
      const secondsPerDay = 24 * 60 * 60;
      const cells = {
        "0,0": 2024,
        "1,0": 2024,
        "2,0": -1,
        "0,1": 1,
        "1,1": 2,
        "2,1": 1,
        "0,2": 2,
        "1,2": 29,
        "2,2": 1,
        "0,3": "2024-01-02 13:04:05",
        "1,3": "2024-01-03 00:30:00",
        "2,3": "bad",
        "0,4": buildDateSerial(2024, 1, 1),
        "1,4": buildDateSerial(2024, 1, 2),
        "2,4": buildDateSerial(2024, 1, 3),
        "0,5": 1,
        "1,5": 2,
        "2,5": 3,
        "0,6": buildDateSerial(2024, 1, 10),
        "1,6": buildDateSerial(2024, 1, 15),
        "2,6": buildDateSerial(2024, 1, 20),
        "0,7": buildDateSerial(2024, 1, 1),
        "1,7": buildDateSerial(2024, 1, 10),
        "2,7": buildDateSerial(2024, 1, 18),
        "0,8": buildDateSerial(2024, 1, 31),
        "1,8": buildDateSerial(2024, 1, 15),
        "2,8": buildDateSerial(2024, 1, 15),
        "0,9": 1,
        "1,9": -1,
        "2,9": 1,
        "0,10": buildDateSerial(2024, 1, 1),
        "1,10": buildDateSerial(2024, 1, 10),
        "2,10": buildDateSerial(2024, 1, 1),
        "0,11": 5,
        "1,11": -5,
        "2,11": 5,
        "0,12": 1,
        "1,12": 11,
        "2,12": "0000011",
        "0,13": buildDateSerial(2024, 1, 3),
        "1,13": buildDateSerial(2024, 1, 8),
        "0,14": buildDateSerial(2012, 1, 1),
        "1,14": buildDateSerial(2024, 1, 1),
        "2,14": buildDateSerial(2024, 1, 31),
        "0,15": buildDateSerial(2012, 7, 30),
        "1,15": buildDateSerial(2024, 1, 10),
        "2,15": buildDateSerial(2024, 2, 29),
        "0,16": 0,
        "1,16": 1,
        "2,16": 4,
        "0,17": 0,
        "1,17": 1655906710,
        "2,17": 1655906568893,
        "0,18": 2,
        "1,18": 1,
        "2,18": 2,
      };
      const context = makeContext(cells);

      let result = evaluate(parse(tokenize("DATE(A1:A3,B1:B3,C1:C3)")), context);
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      let values = unwrapMatrix(result.values);
      expect(values[0][0]).toBe(buildDateSerial(2024, 1, 2));
      expect(values[1][0]).toBe(buildDateSerial(2024, 2, 29));
      expect(values[2][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[2][0] as SpreadsheetError).type).toBe(ErrorType.NUM);

      result = evaluate(parse(tokenize("HOUR(D1:D3)")), context);
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      values = unwrapMatrix(result.values);
      expect(values[0][0]).toBe(13);
      expect(values[1][0]).toBe(0);
      expect(values[2][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[2][0] as SpreadsheetError).type).toBe(ErrorType.VALUE);

      result = evaluate(parse(tokenize("WEEKDAY(E1:E3,F1:F3)")), context);
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      expect(unwrapMatrix(result.values)).toEqual([
        [2],
        [2],
        [2],
      ]);

      result = evaluate(parse(tokenize("WEEKNUM(E1:E3)")), context);
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      expect(unwrapMatrix(result.values)).toEqual([
        [1],
        [1],
        [1],
      ]);

      result = evaluate(parse(tokenize("DAYS(G1:G3,H1:H3)")), context);
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      expect(unwrapMatrix(result.values)).toEqual([
        [9],
        [5],
        [2],
      ]);

      result = evaluate(parse(tokenize("EOMONTH(I1:I3,J1:J3)")), context);
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      expect(unwrapMatrix(result.values)).toEqual([
        [buildDateSerial(2024, 2, 29)],
        [buildDateSerial(2023, 12, 31)],
        [buildDateSerial(2024, 2, 29)],
      ]);

      result = evaluate(parse(tokenize("WORKDAY.INTL(K1:K3,L1:L3,M1:M3,N1:N2)")), context);
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      expect(unwrapMatrix(result.values)).toEqual([
        [buildDateSerial(2024, 1, 10)],
        [buildDateSerial(2024, 1, 2)],
        [buildDateSerial(2024, 1, 10)],
      ]);

      result = evaluate(parse(tokenize("YEARFRAC(O1:O3,P1:P3,Q1:Q3)")), context);
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      values = unwrapMatrix(result.values);
      expect(values[0][0]).toBeCloseTo(0.5805555556, 10);
      expect(values[1][0]).toBeCloseTo(9 / 366, 10);
      expect(values[2][0]).toBeCloseTo(29 / 360, 10);

      result = evaluate(parse(tokenize("EPOCHTODATE(R1:R3,S1:S3)")), context);
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      values = unwrapMatrix(result.values);
      expect(values[0][0]).toBe(buildDateSerial(1970, 1, 1));
      expect(values[1][0]).toBeCloseTo(
        buildDateSerial(2022, 6, 22) + (((14 * 3600) + (5 * 60) + 10) / secondsPerDay),
        10,
      );
      expect(values[2][0]).toBeCloseTo(
        buildDateSerial(2022, 6, 22) + (((14 * 3600) + (2 * 60) + 48.893) / secondsPerDay),
        10,
      );
    });

    it("lifts base conversion helpers over arrays and preserves per-cell conversion errors", () => {
      const cells = {
        "0,0": 15,
        "1,0": 255,
        "2,0": 512,
        "0,1": 8,
        "1,1": 8,
        "2,1": 2,
        "0,2": 255,
        "1,2": 15,
        "2,2": 16.9,
        "0,3": 16,
        "1,3": 2,
        "2,3": 2,
        "0,4": 0,
        "1,4": 10,
        "2,4": 0,
        "0,5": "ff",
        "1,5": "111",
        "2,5": "2",
        "0,6": 16,
        "1,6": 2,
        "2,6": 2,
      };
      const context = makeContext(cells);

      let result = evaluate(parse(tokenize("DEC2BIN(A1:A3,B1:B3)")), context);
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      let values = unwrapMatrix(result.values);
      expect(values[0][0]).toBe("00001111");
      expect(values[1][0]).toBe("11111111");
      expect(values[2][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[2][0] as SpreadsheetError).type).toBe(ErrorType.NUM);

      result = evaluate(parse(tokenize("BASE(C1:C3,D1:D3,E1:E3)")), context);
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      expect(unwrapMatrix(result.values)).toEqual([
        ["FF"],
        ["0000001111"],
        ["10000"],
      ]);

      result = evaluate(parse(tokenize("DECIMAL(F1:F3,G1:G3)")), context);
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      values = unwrapMatrix(result.values);
      expect(values[0][0]).toBe(255);
      expect(values[1][0]).toBe(7);
      expect(values[2][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[2][0] as SpreadsheetError).type).toBe(ErrorType.NUM);
    });

    it("lifts statistical selector helpers over arrays while keeping data ranges aggregate", () => {
      const cells = {
        "0,0": 1,
        "1,0": 2,
        "2,0": 3,
        "3,0": 4,
        "4,0": 5,
        "0,1": 0.25,
        "1,1": 0.5,
        "2,1": 0.75,
        "0,2": 1,
        "1,2": 3,
        "2,2": 5,
        "0,3": 0,
        "1,3": 2,
        "2,3": 4,
        "0,4": 1,
        "1,4": 3,
        "2,4": 5,
        "0,5": 1,
        "1,5": 3,
        "2,5": 5,
        "0,6": 1,
        "1,6": 3,
        "2,6": 5,
        "0,7": 3,
        "1,7": 3,
        "2,7": 3,
        "0,8": 2,
        "1,8": 0,
        "2,8": 1,
        "0,9": 0.2,
        "1,9": 0.4,
        "2,9": 1,
        "0,10": 5,
        "1,10": 4,
        "2,10": 2,
        "3,10": 2,
        "4,10": 1,
        "0,11": 2,
        "1,11": 2,
        "0,12": 0,
        "1,12": 1,
        "0,13": 0.2,
        "1,13": "oops",
        "2,13": 0.4,
      };
      const context = makeContext(cells);

      const getLiftedValues = (formula: string) => {
        const result = evaluate(parse(tokenize(formula)), context);
        expect(isArrayValue(result)).toBe(true);
        if (!isArrayValue(result)) {
          throw new Error("Expected a computed array result");
        }
        return unwrapMatrix(result.values);
      };

      expect(getLiftedValues("PERCENTILE.INC(A1:A5,B1:B3)")).toEqual([[2], [3], [4]]);
      expect(getLiftedValues("PERCENTILE.EXC(A1:A5,B1:B3)")).toEqual([[1.5], [3], [4.5]]);
      expect(getLiftedValues("PERCENTRANK.INC(A1:A5,C1:C3)")).toEqual([[0], [0.5], [1]]);
      expect(getLiftedValues("QUARTILE.INC(A1:A5,D1:D3)")).toEqual([[1], [3], [5]]);
      expect(getLiftedValues("LARGE(A1:A5,E1:E3)")).toEqual([[5], [3], [1]]);
      expect(getLiftedValues("SMALL(A1:A5,F1:F3)")).toEqual([[1], [3], [5]]);

      let values = getLiftedValues("STANDARDIZE(G1:G3,H1:H3,I1:I3)");
      expect(values[0][0]).toBe(-1);
      expect(values[1][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[1][0] as SpreadsheetError).type).toBe(ErrorType.NUM);
      expect(values[2][0]).toBe(2);

      values = getLiftedValues("TRIMMEAN(A1:A5,J1:J3)");
      expect(values[0][0]).toBe(3);
      expect(values[1][0]).toBe(3);
      expect(values[2][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[2][0] as SpreadsheetError).type).toBe(ErrorType.NUM);

      values = getLiftedValues("TRIMMEAN(A1:A5,N1:N3)");
      expect(values[0][0]).toBe(3);
      expect(values[1][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[1][0] as SpreadsheetError).type).toBe(ErrorType.VALUE);
      expect(values[2][0]).toBe(3);

      values = getLiftedValues("RANK.EQ(L1:L2,K1:K5,M1:M2)");
      expect(values[0][0]).toBe(3);
      expect(values[1][0]).toBe(2);

      values = getLiftedValues("RANK.AVG(L1:L2,K1:K5,M1:M2)");
      expect(values[0][0]).toBe(3.5);
      expect(values[1][0]).toBe(2.5);
    });

    it("lifts formatting helpers over arrays and preserves per-cell errors", () => {
      const cells = {
        "0,0": 1234.567,
        "1,0": -89.5,
        "2,0": "oops",
        "0,1": "0.0",
        "1,1": "0.00",
        "2,1": "0",
        "0,2": 1,
        "1,2": 0,
        "2,2": 2,
        "0,3": false,
        "1,3": true,
        "2,3": false,
      };
      const context = makeContext(cells);

      let result = evaluate(parse(tokenize("TEXT(A1:A3,B1:B3)")), context);
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      let values = unwrapMatrix(result.values);
      expect(values[0][0]).toBe("1234.6");
      expect(values[1][0]).toBe("-89.50");
      expect(values[2][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[2][0] as SpreadsheetError).type).toBe(ErrorType.VALUE);

      result = evaluate(parse(tokenize("DOLLAR(A1:A3,C1:C3)")), context);
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      values = unwrapMatrix(result.values);
      expect(values[0][0]).toBe("$1,234.6");
      expect(values[1][0]).toBe("($90)");
      expect(values[2][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[2][0] as SpreadsheetError).type).toBe(ErrorType.VALUE);

      result = evaluate(parse(tokenize("FIXED(A1:A3,C1:C3,D1:D3)")), context);
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      values = unwrapMatrix(result.values);
      expect(values[0][0]).toBe("1,234.6");
      expect(values[1][0]).toBe("-90");
      expect(values[2][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[2][0] as SpreadsheetError).type).toBe(ErrorType.VALUE);
    });

    it("fills omitted formatting defaults when lifting FIXED over arrays", () => {
      const cells = {
        "0,0": 1234.567,
        "1,0": -89.5,
        "2,0": "oops",
      };

      const result = evaluate(parse(tokenize("FIXED(A1:A3)")), makeContext(cells));
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }

      const values = unwrapMatrix(result.values);
      expect(values[0][0]).toBe("1,234.57");
      expect(values[1][0]).toBe("-89.50");
      expect(values[2][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[2][0] as SpreadsheetError).type).toBe(ErrorType.VALUE);
    });

    it("returns #VALUE! for mismatched lifted formatting helper shapes", () => {
      const cells = {
        "0,0": 1234.567,
        "1,0": -89.5,
        "0,1": "0.0",
        "1,1": "0.00",
        "2,1": "0",
        "0,2": 1,
        "1,2": 0,
        "0,3": false,
        "1,3": true,
        "2,3": false,
      };

      let result = evaluate(parse(tokenize("TEXT(A1:A2,B1:B3)")), makeContext(cells));
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);

      result = evaluate(parse(tokenize("FIXED(A1:A2,C1:C2,D1:D3)")), makeContext(cells));
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);
    });

    it("returns #VALUE! for mismatched lifted helper shapes in the new batches", () => {
      const cells = {
        "0,0": 1,
        "1,0": 2,
        "2,0": 3,
        "0,1": 1,
        "1,1": 2,
      };

      let result = evaluate(parse(tokenize("ERF(A1:A3,B1:B2)")), makeContext(cells));
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);

      result = evaluate(parse(tokenize("DATE(A1:A3,B1:B2,1)")), makeContext(cells));
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);

      result = evaluate(parse(tokenize("BASE(A1:A3,B1:B2)")), makeContext(cells));
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);

      result = evaluate(parse(tokenize("COMBIN(A1:A3,B1:B2)")), makeContext(cells));
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);

      result = evaluate(parse(tokenize("STANDARDIZE(A1:A3,B1:B2,1)")), makeContext(cells));
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);
    });

    it("lifts financial helpers over arrays, including principal lifting for FVSCHEDULE", () => {
      const cells = {
        "0,0": 0,
        "1,0": 0.05,
        "2,0": 0,
        "0,1": 10,
        "1,1": 5,
        "2,1": 0,
        "0,2": -100,
        "1,2": -100,
        "2,2": -100,
        "0,3": 0,
        "1,3": 100,
        "2,3": 200,
        "0,4": 0,
        "1,4": 1,
        "2,4": 0,
        "0,5": 1000,
        "1,5": 1000,
        "2,5": 1000,
        "0,6": 200,
        "1,6": 200,
        "2,6": -200,
        "0,7": 10,
        "1,7": 5,
        "2,7": 0,
        "0,8": 1,
        "1,8": 6,
        "2,8": 1,
        "0,9": 1.02,
        "1,9": 1.1,
        "2,9": 1.5,
        "0,10": 16,
        "1,10": 32,
        "2,10": 0.5,
        "0,11": 1.125,
        "1,11": 1.125,
        "2,11": 1.5,
        "0,12": 100,
        "1,12": 200,
        "2,12": 300,
        "0,13": 0.1,
        "2,13": 0.2,
        "0,14": 100,
        "1,14": 200,
        "2,14": 100,
      };
      const context = makeContext(cells);
      const pvRow2 = -(
        -100 * 1.05 * ((1 - Math.pow(1.05, -5)) / 0.05)
        + 100 * Math.pow(1.05, -5)
      );
      const fvRow2 = -(
        -100 * 1.05 * ((Math.pow(1.05, 5) - 1) / 0.05)
        + 1000 * Math.pow(1.05, 5)
      );
      const pmtRow2 = -((1000 * Math.pow(1.05, 5) + 100) * 0.05)
        / ((1 + 0.05) * (Math.pow(1.05, 5) - 1));
      const nperRow2 = Math.log(2) / Math.log(1.05);
      const rriRow1 = Math.pow(2, 1 / 10) - 1;

      let result = evaluate(parse(tokenize("PV(A1:A3,B1:B3,C1:C3,D1:D3,E1:E3)")), context);
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      let values = unwrapMatrix(result.values);
      expect(values[0][0]).toBe(1000);
      expect(values[1][0]).toBeCloseTo(pvRow2);
      expect(values[2][0]).toBe(-200);

      result = evaluate(parse(tokenize("FV(A1:A3,B1:B3,C1:C3,F1:F3,E1:E3)")), context);
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      values = unwrapMatrix(result.values);
      expect(values[0][0]).toBe(0);
      expect(values[1][0]).toBeCloseTo(fvRow2);
      expect(values[2][0]).toBe(-1000);

      result = evaluate(parse(tokenize("PMT(A1:A3,B1:B3,F1:F3,D1:D3,E1:E3)")), context);
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      values = unwrapMatrix(result.values);
      expect(values[0][0]).toBe(-100);
      expect(values[1][0]).toBeCloseTo(pmtRow2);
      expect(values[2][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[2][0] as SpreadsheetError).type).toBe(ErrorType.DIV0);

      result = evaluate(parse(tokenize("NPER(A1:A3,C1:C3,F1:F3,D1:D3,E1:E3)")), context);
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      values = unwrapMatrix(result.values);
      expect(values[0][0]).toBe(10);
      expect(values[1][0]).toBeCloseTo(nperRow2);
      expect(values[2][0]).toBe(12);

      result = evaluate(parse(tokenize("RRI(B1:B3,O1:O3,G1:G3)")), context);
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      values = unwrapMatrix(result.values);
      expect(values[0][0]).toBeCloseTo(rriRow1);
      expect(values[1][0]).toBe(0);
      expect(values[2][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[2][0] as SpreadsheetError).type).toBe(ErrorType.NUM);

      result = evaluate(parse(tokenize("SLN(30000,7500,H1:H3)")), context);
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      values = unwrapMatrix(result.values);
      expect(values[0][0]).toBe(2250);
      expect(values[1][0]).toBe(4500);
      expect(values[2][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[2][0] as SpreadsheetError).type).toBe(ErrorType.DIV0);

      result = evaluate(parse(tokenize("SYD(30000,7500,H1:H3,I1:I3)")), context);
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      values = unwrapMatrix(result.values);
      expect(values[0][0]).toBeCloseTo(4090.909090909091);
      expect(values[1][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[1][0] as SpreadsheetError).type).toBe(ErrorType.NUM);
      expect(values[2][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[2][0] as SpreadsheetError).type).toBe(ErrorType.NUM);

      result = evaluate(parse(tokenize("DOLLARDE(J1:J3,K1:K3)")), context);
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      values = unwrapMatrix(result.values);
      expect(values[0][0]).toBe(1.125);
      expect(values[1][0]).toBe(1.3125);
      expect(values[2][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[2][0] as SpreadsheetError).type).toBe(ErrorType.DIV0);

      result = evaluate(parse(tokenize("DOLLARFR(L1:L3,K1:K3)")), context);
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      values = unwrapMatrix(result.values);
      expect(values[0][0]).toBe(1.02);
      expect(values[1][0]).toBe(1.04);
      expect(values[2][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[2][0] as SpreadsheetError).type).toBe(ErrorType.DIV0);

      result = evaluate(parse(tokenize("FVSCHEDULE(M1:M3,N1:N3)")), context);
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      expect(unwrapMatrix(result.values)).toEqual([
        [132],
        [264],
        [396],
      ]);
    });

    it("fills omitted financial defaults when lifting PV over arrays", () => {
      const cells = {
        "0,0": 0,
        "1,0": 0.05,
        "2,0": 0,
        "0,1": 10,
        "1,1": 5,
        "2,1": 0,
        "0,2": -100,
        "1,2": -100,
        "2,2": -100,
      };
      const pvRow2 = -(-100 * ((1 - Math.pow(1.05, -5)) / 0.05));

      const result = evaluate(parse(tokenize("PV(A1:A3,B1:B3,C1:C3)")), makeContext(cells));
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }

      const values = unwrapMatrix(result.values);
      expect(values[0][0]).toBe(1000);
      expect(values[1][0]).toBeCloseTo(pvRow2);
      expect(values[2][0]).toBe(0);
    });

    it("lifts financial depreciation helpers over arrays, including omitted DDB defaults", () => {
      const cells = {
        "0,0": 1000000,
        "1,0": 1000,
        "2,0": 0,
        "0,1": 100000,
        "1,1": 100,
        "2,1": 0,
        "0,2": 6,
        "1,2": 5,
        "2,2": 5,
        "0,3": 1,
        "1,3": 6,
        "2,3": 1,
        "0,4": 7,
        "1,4": 12,
        "2,4": 12,
        "0,5": 2400,
        "1,5": 2400,
        "2,5": 2400,
        "0,6": 300,
        "1,6": 300,
        "2,6": 300,
        "0,7": 3650,
        "1,7": 10,
        "2,7": 10,
        "0,8": 1,
        "1,8": 10,
        "2,8": 0,
        "0,9": 0,
        "1,9": 0,
        "2,9": 6,
        "0,10": 1,
        "1,10": 0.875,
        "2,10": 10,
        "0,11": 2,
        "1,11": 1.5,
        "2,11": 2,
        "0,12": true,
      };
      const context = makeContext(cells);

      let result = evaluate(parse(tokenize("DB(A1:A3,B1:B3,C1:C3,D1:D3,E1:E3)")), context);
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      let values = unwrapMatrix(result.values);
      expect(values[0][0]).toBeCloseTo(186083.33333333334, 12);
      expect(values[1][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[1][0] as SpreadsheetError).type).toBe(ErrorType.NUM);
      expect(values[2][0]).toBe(0);

      result = evaluate(parse(tokenize("DDB(F1:F3,G1:G3,H1:H3,I1:I3)")), context);
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      values = unwrapMatrix(result.values);
      expect(values[0][0]).toBeCloseTo(1.3150684931506849, 12);
      expect(values[1][0]).toBeCloseTo(22.122547200000042, 12);
      expect(values[2][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[2][0] as SpreadsheetError).type).toBe(ErrorType.NUM);

      result = evaluate(parse(tokenize("VDB(F1:F3,G1:G3,H1:H3,J1:J3,K1:K3,L1:L3,M1)")), context);
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      values = unwrapMatrix(result.values);
      expect(values[0][0]).toBeCloseTo(1.3150684931506849, 12);
      expect(values[1][0]).toBeCloseTo(315, 12);
      expect(values[2][0]).toBeCloseTo(329.1456000000001, 12);
    });

    it("lifts financial TVM follow-ons over arrays and preserves strict validation", () => {
      const cells = {
        "0,0": 0.1 / 12,
        "1,0": 0.05,
        "2,0": 0,
        "0,1": 1,
        "1,1": 0,
        "2,1": 1,
        "0,2": 24,
        "1,2": 12,
        "2,2": 10,
        "0,3": 2000,
        "1,3": 1000,
        "2,3": 1000,
        "0,4": 0.05,
        "1,4": 0.1 / 12,
        "2,4": 0,
        "0,5": 1,
        "1,5": 1,
        "2,5": 1,
        "0,6": 10,
        "1,6": 36,
        "2,6": 10,
        "0,7": 1000,
        "1,7": 8000,
        "2,7": 1000,
        "0,8": 0,
        "1,8": 0,
        "2,8": 0,
        "0,9": 1,
        "1,9": 0,
        "2,9": 0,
        "0,10": 0.05,
        "1,10": 0.05,
        "2,10": 0.05,
        "0,11": 1,
        "1,11": 6,
        "2,11": 1,
        "0,12": 10,
        "1,12": 6,
        "2,12": 0,
        "0,13": 1000,
        "1,13": 200,
        "2,13": 100,
        "0,14": 0.0525,
        "1,14": 0.1,
        "2,14": true,
        "0,15": 4,
        "1,15": 12,
        "2,15": 4,
        "0,16": 0.05354266737075819,
        "1,16": 0.10471306744129683,
        "2,16": "oops",
        "0,17": 4,
        "1,17": 12,
        "2,17": 4,
        "0,18": 0.1,
        "1,18": 0.05,
        "2,18": true,
        "0,19": 100,
        "1,19": 100,
        "2,19": 100,
        "0,20": 121,
        "1,20": 110.25,
        "2,20": 121,
      };
      const context = makeContext(cells);

      let result = evaluate(parse(tokenize("PPMT(A1:A3,B1:B3,C1:C3,D1:D3)")), context);
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      let values = unwrapMatrix(result.values);
      expect(values[0][0]).toBeCloseTo(-75.62318600836664, 12);
      expect(values[1][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[1][0] as SpreadsheetError).type).toBe(ErrorType.NUM);
      expect(values[2][0]).toBe(-100);

      result = evaluate(parse(tokenize("IPMT(E1:E3,F1:F3,G1:G3,H1:H3,I1:I3,J1:J3)")), context);
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      values = unwrapMatrix(result.values);
      expect(values[0][0]).toBe(0);
      expect(values[1][0]).toBeCloseTo(-66.66666666666667, 12);
      expect(values[2][0]).toBe(0);

      result = evaluate(parse(tokenize("ISPMT(K1:K3,L1:L3,M1:M3,N1:N3)")), context);
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      values = unwrapMatrix(result.values);
      expect(values[0][0]).toBe(-45);
      expect(values[1][0]).toBe(0);
      expect(values[2][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[2][0] as SpreadsheetError).type).toBe(ErrorType.DIV0);

      result = evaluate(parse(tokenize("EFFECT(O1:O3,P1:P3)")), context);
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      values = unwrapMatrix(result.values);
      expect(values[0][0]).toBeCloseTo(0.05354266737075819, 12);
      expect(values[1][0]).toBeCloseTo(0.10471306744129683, 12);
      expect(values[2][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[2][0] as SpreadsheetError).type).toBe(ErrorType.VALUE);

      result = evaluate(parse(tokenize("NOMINAL(Q1:Q3,R1:R3)")), context);
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      values = unwrapMatrix(result.values);
      expect(values[0][0]).toBeCloseTo(0.0525, 12);
      expect(values[1][0]).toBeCloseTo(0.1, 12);
      expect(values[2][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[2][0] as SpreadsheetError).type).toBe(ErrorType.VALUE);

      result = evaluate(parse(tokenize("PDURATION(S1:S3,T1:T3,U1:U3)")), context);
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      values = unwrapMatrix(result.values);
      expect(values[0][0]).toBeCloseTo(2, 12);
      expect(values[1][0]).toBeCloseTo(2, 12);
      expect(values[2][0]).toBeInstanceOf(SpreadsheetError);
      expect((values[2][0] as SpreadsheetError).type).toBe(ErrorType.VALUE);
    });

    it("returns #VALUE! for mismatched lifted financial helper shapes", () => {
      const cells = {
        "0,0": 0,
        "1,0": 0.05,
        "0,1": 10,
        "1,1": 5,
        "2,1": 3,
      };

      let result = evaluate(parse(tokenize("PV(A1:A2,B1:B3,-100)")), makeContext(cells));
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);

      result = evaluate(parse(tokenize("SYD(30000,7500,A1:A2,B1:B3)")), makeContext(cells));
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);

      result = evaluate(parse(tokenize("DDB(A1:A2,B1:B3,10,1)")), makeContext(cells));
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);

      result = evaluate(parse(tokenize("EFFECT(A1:A2,B1:B3)")), makeContext(cells));
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);

      result = evaluate(parse(tokenize("PPMT(A1:A2,B1:B3,24,2000)")), makeContext(cells));
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);
    });
  });

  describe("cell references", () => {
    it("reads cell values", () => {
      expect(evalFormula("A1 + B1", { "0,0": 10, "0,1": 20 })).toBe(30);
    });

    it("treats empty cells as null (0 in arithmetic)", () => {
      expect(evalFormula("A1 + 1")).toBe(1);
    });
  });

  describe("functions", () => {
    it("SUM", () => {
      const cells = { "0,0": 1, "1,0": 2, "2,0": 3 };
      expect(evalFormula("SUM(A1:A3)", cells)).toBe(6);
    });

    it("localized French SUM with semicolon separators", () => {
      const cells = { "0,0": 1, "0,1": 2, "0,2": 3 };
      expect(evalFormula("SOMME(A1;B1;C1)", cells, { decimalSeparator: "," })).toBe(6);
    });

    it("localized French SUM accepts decimal commas in semicolon-separated calls", () => {
      expect(evalFormula("SOMME(1,5;2)", {}, { decimalSeparator: "," })).toBe(3.5);
    });

    it("AVG", () => {
      const cells = { "0,0": 10, "1,0": 20, "2,0": 30 };
      expect(evalFormula("AVG(A1:A3)", cells)).toBe(20);
    });

    it("MIN", () => {
      const cells = { "0,0": 5, "1,0": 2, "2,0": 8 };
      expect(evalFormula("MIN(A1:A3)", cells)).toBe(2);
    });

    it("MAX", () => {
      const cells = { "0,0": 5, "1,0": 2, "2,0": 8 };
      expect(evalFormula("MAX(A1:A3)", cells)).toBe(8);
    });

    it("COUNT", () => {
      const cells = { "0,0": 1, "1,0": "hello", "2,0": 3 };
      expect(evalFormula("COUNT(A1:A3)", cells)).toBe(2);
    });

    it("IF true branch", () => {
      expect(evalFormula("IF(TRUE, 1, 2)")).toBe(1);
    });

    it("IF false branch", () => {
      expect(evalFormula("IF(FALSE, 1, 2)")).toBe(2);
    });

    it("localized French IF", () => {
      expect(evalFormula("SI(VRAI; 1; 2)", {}, { decimalSeparator: "," })).toBe(1);
    });

    it("IF with condition expression", () => {
      const cells = { "0,0": 10 };
      expect(evalFormula("IF(A1 > 5, A1, 0)", cells)).toBe(10);
    });

    it("IF stays lazy for scalar branches", () => {
      expect(evalFormula('IF(TRUE, 1, FIND("x", "abc"))')).toBe(1);
      expect(evalFormula('IF(FALSE, FIND("x", "abc"), 2)')).toBe(2);
    });

    it("CONCATENATE", () => {
      expect(evalFormula('CONCATENATE("a", "b", "c")')).toBe("abc");
    });

    it("CONCAT alias", () => {
      expect(evalFormula('CONCAT("a", "b", "c")')).toBe("abc");
    });

    it("keeps commas as argument separators in comma-separated calls", () => {
      expect(evalFormula("SUM(1,2)")).toBe(3);
    });

    it("LEN", () => {
      expect(evalFormula('LEN("hello")')).toBe(5);
    });

    it("UPPER", () => {
      expect(evalFormula('UPPER("hello")')).toBe("HELLO");
    });

    it("LOWER", () => {
      expect(evalFormula('LOWER("HELLO")')).toBe("hello");
    });

    it("TRIM collapses repeated spaces", () => {
      expect(evalFormula('TRIM("  hello   world  ")')).toBe("hello world");
    });

    it("EXACT", () => {
      expect(evalFormula('EXACT("Hello", "Hello")')).toBe(true);
      expect(evalFormula('EXACT("Hello", "hello")')).toBe(false);
    });

    it("SUBSTITUTE replaces all matches by default", () => {
      expect(evalFormula('SUBSTITUTE("banana", "a", "o")')).toBe("bonono");
    });

    it("SUBSTITUTE can replace a specific occurrence", () => {
      expect(evalFormula('SUBSTITUTE("banana", "a", "o", 2)')).toBe("banona");
    });

    it("REPLACE", () => {
      expect(evalFormula('REPLACE("abcdef", 2, 3, "Z")')).toBe("aZef");
    });

    it("FIND is case-sensitive", () => {
      expect(evalFormula('FIND("lo", "Hello")')).toBe(4);
      const result = evalFormula('FIND("LO", "Hello")');
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);
    });

    it("SEARCH is case-insensitive", () => {
      expect(evalFormula('SEARCH("LO", "Hello")')).toBe(4);
    });

    it("uses Excel Unicode character counting for surrogate pairs", () => {
      expect(evalFormula('LEFT("😀x",1)')).toBe("😀");
      expect(evalFormula('RIGHT("x😀",1)')).toBe("😀");
      expect(evalFormula('MID("x😀y",2,1)')).toBe("😀");
      expect(evalFormula('LEN("😀")')).toBe(1);
      expect(evalFormula('REPLACE("😀x",1,1,"Z")')).toBe("Zx");
      expect(evalFormula('FIND("y","x😀y")')).toBe(3);
      expect(evalFormula('SEARCH("y","x😀y")')).toBe(3);
    });

    it("ABS", () => {
      expect(evalFormula("ABS(-5)")).toBe(5);
    });

    it("ROUND", () => {
      expect(evalFormula("ROUND(3.14159, 2)")).toBe(3.14);
    });

    it("rounds halves away from zero", () => {
      expect(evalFormula("ROUND(1.005, 2)")).toBe(1.01);
      expect(evalFormula("ROUND(-1.005, 2)")).toBe(-1.01);
    });

    it("MOD", () => {
      expect(evalFormula("MOD(10, 3)")).toBe(1);
    });

    it("POWER", () => {
      expect(evalFormula("POWER(2, 10)")).toBe(1024);

      let result = evalFormula("POWER(-1, 0.5)");
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.NUM);

      result = evalFormula("POWER(10, 400)");
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.NUM);
    });

    it("ROUNDUP, ROUNDDOWN, TRUNC, QUOTIENT, EVEN, and ODD", () => {
      expect(evalFormula("ROUNDUP(3.14159, 3)")).toBe(3.142);
      expect(evalFormula("ROUNDUP(-3.14159, 1)")).toBe(-3.2);
      expect(evalFormula("ROUNDDOWN(3.14159, 3)")).toBe(3.141);
      expect(evalFormula("ROUNDDOWN(-3.14159, 1)")).toBe(-3.1);
      expect(evalFormula("TRUNC(-8.9)")).toBe(-8);
      expect(evalFormula("TRUNC(31415.92654, -2)")).toBe(31400);
      expect(evalFormula("QUOTIENT(5, 2)")).toBe(2);
      expect(evalFormula("QUOTIENT(-10, 3)")).toBe(-3);
      expect(evalFormula("EVEN(3)")).toBe(4);
      expect(evalFormula("EVEN(-1)")).toBe(-2);
      expect(evalFormula("ODD(1.5)")).toBe(3);
      expect(evalFormula("ODD(-2)")).toBe(-3);
    });

    it("PI, SQRT, SQRTPI, SIGN, EXP, LN, LOG, LOG10, RADIANS, and DEGREES", () => {
      expect(evalFormula("PI()")).toBeCloseTo(Math.PI);
      expect(evalFormula("SQRT(81)")).toBe(9);
      expect(evalFormula("SQRTPI(9)")).toBeCloseTo(Math.sqrt(9 * Math.PI));
      expect(evalFormula("SIGN(-42)")).toBe(-1);
      expect(evalFormula("SIGN(0)")).toBe(0);
      expect(evalFormula("SIGN(42)")).toBe(1);
      expect(evalFormula("EXP(1)")).toBeCloseTo(Math.E);
      expect(evalFormula("LN(EXP(3))")).toBeCloseTo(3);
      expect(evalFormula("LOG(8, 2)")).toBeCloseTo(3);
      expect(evalFormula("LOG(1000)")).toBeCloseTo(3);
      expect(evalFormula("LOG10(100000)")).toBe(5);
      expect(evalFormula("RADIANS(180)")).toBeCloseTo(Math.PI);
      expect(evalFormula("DEGREES(PI())")).toBeCloseTo(180);
    });

    it("evaluates scalar trig, inverse trig, and hyperbolic trig helpers", () => {
      expect(evalFormula("COS(PI())")).toBeCloseTo(-1);
      expect(evalFormula("SIN(PI()/2)")).toBeCloseTo(1);
      expect(evalFormula("TAN(PI()/4)")).toBeCloseTo(1);
      expect(evalFormula("ACOS(-0.5)")).toBeCloseTo((2 * Math.PI) / 3);
      expect(evalFormula("ASIN(0.5)")).toBeCloseTo(Math.PI / 6);
      expect(evalFormula("ATAN(1)")).toBeCloseTo(Math.PI / 4);
      expect(evalFormula("ATAN2(-1, -1)")).toBeCloseTo((-3 * Math.PI) / 4);
      expect(evalFormula("COSH(4)")).toBeCloseTo(Math.cosh(4));
      expect(evalFormula("SINH(-2)")).toBeCloseTo(Math.sinh(-2));
      expect(evalFormula("TANH(0.5)")).toBeCloseTo(Math.tanh(0.5));
      expect(evalFormula("ACOSH(2)")).toBeCloseTo(Math.acosh(2));
      expect(evalFormula("ASINH(-2)")).toBeCloseTo(Math.asinh(-2));
      expect(evalFormula("ATANH(0.76159416)")).toBeCloseTo(Math.atanh(0.76159416), 7);
    });

    it("evaluates reciprocal scalar trig and inverse cotangent helpers", () => {
      expect(evalFormula("ACOT(2)")).toBeCloseTo(Math.atan2(1, 2));
      expect(evalFormula("ACOT(-1)")).toBeCloseTo((3 * Math.PI) / 4);
      expect(evalFormula("COT(PI()/4)")).toBeCloseTo(1);
      expect(evalFormula("CSC(PI()/2)")).toBeCloseTo(1);
      expect(evalFormula("SEC(PI()/3)")).toBeCloseTo(2);
      expect(evalFormula("ACOTH(2)")).toBeCloseTo(Math.atanh(0.5));
      expect(evalFormula("COTH(2)")).toBeCloseTo(1 / Math.tanh(2));
      expect(evalFormula("CSCH(1.5)")).toBeCloseTo(1 / Math.sinh(1.5));
      expect(evalFormula("SECH(1.5)")).toBeCloseTo(1 / Math.cosh(1.5));
    });

    it("enforces the documented reciprocal hyperbolic trig bound", () => {
      let result = evalFormula("COTH(134217728)");
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.NUM);

      result = evalFormula("CSCH(134217728)");
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.NUM);

      result = evalFormula("SECH(134217728)");
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.NUM);
    });

    it("supports localized French scalar math helpers", () => {
      expect(evalFormula("RACINE(81)", {}, { decimalSeparator: "," })).toBe(9);
      expect(evalFormula("SQRTPI(9)", {}, { decimalSeparator: "," })).toBeCloseTo(Math.sqrt(9 * Math.PI));
      expect(evalFormula("SIGNE(-5)", {}, { decimalSeparator: "," })).toBe(-1);
      expect(evalFormula("DEGRES(PI())", {}, { decimalSeparator: "," })).toBeCloseTo(180);
      expect(evalFormula("ARRONDI.SUP(3,14159;3)", {}, { decimalSeparator: "," })).toBe(3.142);
      expect(evalFormula("ARRONDI.INF(-3,14159;1)", {}, { decimalSeparator: "," })).toBe(-3.1);
      expect(evalFormula("TRONQUE(-8,9)", {}, { decimalSeparator: "," })).toBe(-8);
      expect(evalFormula("PAIR(1,5)", {}, { decimalSeparator: "," })).toBe(2);
      expect(evalFormula("IMPAIR(-2)", {}, { decimalSeparator: "," })).toBe(-3);
    });

    it("supports localized French scalar trig helpers", () => {
      expect(evalFormula("COS(PI())", {}, { decimalSeparator: "," })).toBeCloseTo(-1);
      expect(evalFormula("SIN(PI()/2)", {}, { decimalSeparator: "," })).toBeCloseTo(1);
      expect(evalFormula("ATAN2(-1;-1)", {}, { decimalSeparator: "," })).toBeCloseTo((-3 * Math.PI) / 4);
      expect(evalFormula("TANH(0,5)", {}, { decimalSeparator: "," })).toBeCloseTo(Math.tanh(0.5));
      expect(evalFormula("ACOSH(2)", {}, { decimalSeparator: "," })).toBeCloseTo(Math.acosh(2));
      expect(evalFormula("ATANH(0,5)", {}, { decimalSeparator: "," })).toBeCloseTo(Math.atanh(0.5));
    });

    it("supports localized French reciprocal trig helpers", () => {
      expect(evalFormula("ACOT(2)", {}, { decimalSeparator: "," })).toBeCloseTo(Math.atan2(1, 2));
      expect(evalFormula("COT(PI()/4)", {}, { decimalSeparator: "," })).toBeCloseTo(1);
      expect(evalFormula("SEC(PI()/3)", {}, { decimalSeparator: "," })).toBeCloseTo(2);
      expect(evalFormula("ACOTH(2)", {}, { decimalSeparator: "," })).toBeCloseTo(Math.atanh(0.5));
      expect(evalFormula("COTH(0,5)", {}, { decimalSeparator: "," })).toBeCloseTo(1 / Math.tanh(0.5));
      expect(evalFormula("CSCH(1,5)", {}, { decimalSeparator: "," })).toBeCloseTo(1 / Math.sinh(1.5));
      expect(evalFormula("SECH(1,5)", {}, { decimalSeparator: "," })).toBeCloseTo(1 / Math.cosh(1.5));
    });

    it("evaluates scalar significance rounding and combinatorics helpers", () => {
      expect(evalFormula("CEILING(2.5, 2)")).toBe(4);
      expect(evalFormula("CEILING(-2.5, 2)")).toBe(-2);
      expect(evalFormula("CEILING(-4, 2)")).toBe(-4);
      expect(evalFormula("CEILING.MATH(-5.5, 2, -1)")).toBe(-6);
      expect(evalFormula("CEILING.MATHS(-5.5, 2, -1)")).toBe(-6);
      expect(evalFormula("CEILING.PRECISE(-4.3, -2)")).toBe(-4);
      expect(evalFormula("ISO.CEILING(-4.3, 2)")).toBe(-4);
      expect(evalFormula("FLOOR(2.5, 2)")).toBe(2);
      expect(evalFormula("FLOOR(-2.5, 2)")).toBe(-4);
      expect(evalFormula("FLOOR.MATH(-5.5, 2, -1)")).toBe(-4);
      expect(evalFormula("FLOOR.PRECISE(-3.2, 1)")).toBe(-4);
      expect(evalFormula("MROUND(1.3, 0.2)")).toBeCloseTo(1.4);
      expect(evalFormula("FACT(5)")).toBe(120);
      expect(evalFormula("FACTDOUBLE(7)")).toBe(105);
      expect(evalFormula("COMBIN(8, 2)")).toBe(28);
      expect(evalFormula("COMBINA(4, 3)")).toBe(20);
    });

    it("supports localized French significance rounding helpers", () => {
      expect(evalFormula("PLAFOND(2,5;2)", {}, { decimalSeparator: "," })).toBe(4);
      expect(evalFormula("PLAFOND.MATH(-5,5;2;-1)", {}, { decimalSeparator: "," })).toBe(-6);
      expect(evalFormula("PLAFOND.PRECIS(-4,3;-2)", {}, { decimalSeparator: "," })).toBe(-4);
      expect(evalFormula("ISO.PLAFOND(-4,3;2)", {}, { decimalSeparator: "," })).toBe(-4);
      expect(evalFormula("PLANCHER(2,5;2)", {}, { decimalSeparator: "," })).toBe(2);
      expect(evalFormula("PLANCHER.MATH(-5,5;2;-1)", {}, { decimalSeparator: "," })).toBe(-4);
      expect(evalFormula("PLANCHER.PRECIS(-3,2;1)", {}, { decimalSeparator: "," })).toBe(-4);
      expect(evalFormula("ARRONDI.AU.MULTIPLE(1,3;0,2)", {}, { decimalSeparator: "," })).toBeCloseTo(1.4);
      expect(evalFormula("FACT(5)", {}, { decimalSeparator: "," })).toBe(120);
      expect(evalFormula("FACTDOUBLE(7)", {}, { decimalSeparator: "," })).toBe(105);
      expect(evalFormula("COMBIN(8;2)", {}, { decimalSeparator: "," })).toBe(28);
      expect(evalFormula("COMBINA(4;3)", {}, { decimalSeparator: "," })).toBe(20);
    });

    it("evaluates scalar integer and series helpers", () => {
      const cells = {
        "0,0": 1,
        "0,1": "skip",
        "1,0": true,
        "1,1": new SpreadsheetError(ErrorType.NA),
        "2,0": 1,
        "3,0": -1 / 2,
        "4,0": 1 / 24,
        "5,0": -1 / 720,
      };

      expect(evalFormula("GCD(24, 36, 54)", cells)).toBe(6);
      expect(evalFormula("LCM(5, 6, 15)", cells)).toBe(30);
      expect(evalFormula("MULTINOMIAL(2, 3, 4)", cells)).toBe(1260);
      expect(evalFormula('SUMSQ(3, "4", A1:B2)', cells)).toBe(26);
      expect(evalFormula("SERIESSUM(PI()/4, 0, 2, A3:A6)", cells))
        .toBeCloseTo(0.7071032148228457);
      expect(
        evalFormula(
          "SERIESSUM(PI()/4, 0, 2, {1,-0.5,0.041666666666666664,-0.001388888888888889})",
          cells,
        ),
      )
        .toBeCloseTo(0.7071032148228457);
    });

    it("supports localized French scalar integer and series helpers", () => {
      const cells = {
        "0,0": 1,
        "1,0": -1 / 2,
        "2,0": 1 / 24,
        "3,0": -1 / 720,
      };

      expect(evalFormula("PGCD(24;36;54)", cells, { decimalSeparator: "," })).toBe(6);
      expect(evalFormula("PPCM(5;6;15)", cells, { decimalSeparator: "," })).toBe(30);
      expect(evalFormula("MULTINOMIALE(2;3;4)", cells, { decimalSeparator: "," })).toBe(1260);
      expect(evalFormula("SOMME.CARRES(3;4)", cells, { decimalSeparator: "," })).toBe(25);
      expect(evalFormula("SOMME.SERIES(PI()/4;0;2;A1:A4)", cells, { decimalSeparator: "," }))
        .toBeCloseTo(0.7071032148228457);
    });

    it("lifts SERIESSUM over scalar selector args while keeping coefficients aggregate-only", () => {
      const cells = {
        "0,0": 2,
        "1,0": 3,
        "2,0": 4,
        "0,1": 0,
        "1,1": 1,
        "2,1": 0,
        "0,2": 1,
        "1,2": 2,
        "2,2": 1,
        "0,3": 1,
        "0,4": 2,
      };

      const result = evaluate(
        parse(tokenize("SERIESSUM(A1:A3,B1:B3,C1:C3,D1:E1)")),
        makeContext(cells),
      );

      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      expect(unwrapMatrix(result.values)).toEqual([[5], [57], [9]]);
    });

    it("returns spreadsheet errors for invalid scalar math domains and reciprocal trig singularities", () => {
      let result = evalFormula("SQRT(-1)");
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.NUM);

      result = evalFormula("SQRTPI(-1)");
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.NUM);

      result = evalFormula("LN(0)");
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.NUM);

      result = evalFormula("LOG(10, 1)");
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.DIV0);

      result = evalFormula("LOG10(-10)");
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.NUM);

      result = evalFormula("ACOS(2)");
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.NUM);

      result = evalFormula("ASIN(-2)");
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.NUM);

      result = evalFormula("ACOSH(0.5)");
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.NUM);

      result = evalFormula("ATANH(1)");
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.NUM);

      result = evalFormula("ACOTH(1)");
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.NUM);

      result = evalFormula("ATAN2(0, 0)");
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.DIV0);

      result = evalFormula("COT(0)");
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.DIV0);

      result = evalFormula("CSC(PI())");
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.DIV0);

      result = evalFormula("SEC(PI()/2)");
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.DIV0);

      result = evalFormula("COTH(0)");
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.DIV0);

      result = evalFormula("CSCH(0)");
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.DIV0);

      result = evalFormula("COTH(134217728)");
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.NUM);

      result = evalFormula("CSCH(134217728)");
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.NUM);

      result = evalFormula("SECH(134217728)");
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.NUM);
    });

    it("ISEVEN and ISODD truncate decimals before checking parity", () => {
      expect(evalFormula("ISEVEN(2.5)")).toBe(true);
      expect(evalFormula("ISODD(2.5)")).toBe(false);
      expect(evalFormula("ISODD(-1)")).toBe(true);
      expect(evalFormula("ISEVEN(0)")).toBe(true);
    });

    it("supports localized French parity predicates", () => {
      expect(evalFormula("EST.PAIR(2,5)", {}, { decimalSeparator: "," })).toBe(true);
      expect(evalFormula("EST.IMPAIR(-1)", {}, { decimalSeparator: "," })).toBe(true);
    });

    it("returns spreadsheet errors for invalid rounding/parity inputs", () => {
      let result = evalFormula("ROUNDUP(1)");
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);

      result = evalFormula("QUOTIENT(1, 0)");
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.DIV0);

      result = evalFormula('ISEVEN("hello")');
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);

      result = evalFormula('ISEVEN("2")');
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);

      result = evalFormula("ISEVEN(TRUE)");
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);

      result = evalFormula('ISODD("3")');
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);
    });

    it("returns spreadsheet errors for invalid scalar significance and combinatorics domains", () => {
      let result = evalFormula("CEILING(2.5, -2)");
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.NUM);

      result = evalFormula("CEILING(-5, 2)");
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.NUM);

      result = evalFormula("FLOOR(2.5, -2)");
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.NUM);

      result = evalFormula("FACT(-1)");
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.NUM);

      result = evalFormula("FACTDOUBLE(-1)");
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.NUM);

      result = evalFormula("COMBIN(2, 3)");
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.NUM);

      result = evalFormula("COMBINA(2, 3)");
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.NUM);

      result = evalFormula("MROUND(5, -2)");
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.NUM);
    });

    it("returns spreadsheet errors for invalid scalar integer and series helpers", () => {
      let result = evalFormula("GCD(-1, 2)");
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.NUM);

      result = evalFormula("LCM(9007199254740992, 2)");
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.NUM);

      result = evalFormula("MULTINOMIAL(2, -1)");
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.NUM);

      result = evalFormula('SERIESSUM(1, 0, 2, "oops")');
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);

      result = evalFormula('SUMSQ("oops")');
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);
    });

    it("TRUE and FALSE functions", () => {
      expect(evalFormula("TRUE()")).toBe(true);
      expect(evalFormula("FALSE()")).toBe(false);
      expect(evalFormula("VRAI()")).toBe(true);
      expect(evalFormula("FAUX()")).toBe(false);
    });

    it("IFERROR", () => {
      expect(evalFormula('IFERROR(FIND("x", "abc"), 99)')).toBe(99);
      expect(evalFormula('IFERROR(10, 99)')).toBe(10);
      expect(evalFormula("IFERROR(1/0,A1)", {})).toBe("");
    });

    it("NA returns #N/A and IFNA only catches that error type", () => {
      let result = evalFormula("NA()");
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.NA);

      expect(evalFormula("IFNA(NA(), 99)")).toBe(99);
      expect(evalFormula("IFNA(10, FIND(\"x\", \"abc\"))")).toBe(10);
      expect(evalFormula("IFNA(NA(), A1)", {})).toBe("");

      result = evalFormula('IFNA(FIND("x", "abc"), 99)');
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);
    });

    it("XOR returns true when an odd number of arguments are truthy", () => {
      expect(evalFormula("XOR(TRUE, FALSE, TRUE)")).toBe(false);
      expect(evalFormula("XOR(TRUE, 0, 2)")).toBe(false);
      expect(evalFormula("XOR(TRUE, FALSE, 2)")).toBe(false);
      expect(evalFormula("XOR(TRUE, FALSE, FALSE)")).toBe(true);
    });

    it("keeps AND and OR from spilling over range inputs", () => {
      // AND/OR scan all cells in a range and aggregate to a scalar (no spill).
      // A2=0 (false) makes AND false; A1=1 (true) makes OR true.
      const cells = {
        "0,0": 1,
        "1,0": 0,
        "2,0": 2,
      };

      const andResult = evaluate(parse(tokenize("AND(A1:A3)")), makeContext(cells));
      const orResult = evaluate(parse(tokenize("OR(A1:A3)")), makeContext(cells));

      expect(isArrayValue(andResult)).toBe(false);
      expect(isArrayValue(orResult)).toBe(false);
      expect(andResult).toBe(false); // A2=0 is falsy → AND returns false
      expect(orResult).toBe(true);
    });

    it("IFS returns the first matching branch and evaluates lazily", () => {
      expect(evalFormula("IFS(FALSE, 1, 2 < 3, 4, TRUE, 5)")).toBe(4);
      expect(evalFormula('IFS(TRUE, 1, FIND("x", "abc"), 2)')).toBe(1);
    });

    it("IFS returns #N/A when no condition matches", () => {
      // All conditions must be strict booleans; numeric 0 is #VALUE!, not a no-match.
      const result = evalFormula("IFS(FALSE, 1, FALSE, 2)");
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.NA);
    });

    it("SWITCH matches cases, falls back to defaults, and stays lazy", () => {
      expect(evalFormula('SWITCH(2, 1, "one", 2, "two", "other")')).toBe("two");
      expect(evalFormula('SWITCH("Hi", "hi", 1, 0)')).toBe(1);
      expect(evalFormula('SWITCH("x", "a", 1, "other")')).toBe("other");
      expect(evalFormula('SWITCH(1, 1, 10, FIND("x", "abc"), 20)')).toBe(10);
    });

    it("SWITCH returns #N/A when no case matches and no default is provided", () => {
      const result = evalFormula("SWITCH(3, 1, 10, 2, 20)");
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.NA);
    });

    it("CHAR and CODE convert between text and character codes", () => {
      expect(evalFormula("CHAR(65)")).toBe("A");
      expect(evalFormula('CODE("A")')).toBe(65);
      expect(evalFormula("CHAR(66.9)")).toBe("B");
    });

    it("TEXTSPLIT respects row delimiters and TEXTBEFORE/TEXTAFTER use if_not_found for missing large instances", () => {
      const splitResult = evaluate(parse(tokenize('TEXTSPLIT("a,b;c,d",",",";")')), makeContext());
      expect(isArrayValue(splitResult)).toBe(true);
      if (!isArrayValue(splitResult)) {
        throw new Error("Expected a computed array result");
      }
      expect(unwrapMatrix(splitResult.values)).toEqual([
        ["a", "b"],
        ["c", "d"],
      ]);

      expect(evalFormula('ROWS(TEXTSPLIT("a,b;c,d",",",";"))')).toBe(2);
      expect(evalFormula('COLUMNS(TEXTSPLIT("a,b;c,d",",",";"))')).toBe(2);
      expect(evalFormula('COLUMNS(TEXTSPLIT("A-b","a","|",0,1))')).toBe(2);
      expect(evalFormula('TEXTBEFORE("a-b","-",99,0,0,"NF")')).toBe("NF");
      expect(evalFormula('TEXTAFTER("a-b","-",99,0,0,"NF")')).toBe("NF");
    });

    it("RAND and RANDBETWEEN produce deterministic ranges when randomness is mocked", () => {
      vi.spyOn(Math, "random")
        .mockReturnValueOnce(0.125)
        .mockReturnValueOnce(0)
        .mockReturnValueOnce(0.999999);

      expect(evalFormula("RAND()")).toBeCloseTo(0.125);
      expect(evalFormula("RANDBETWEEN(1.2, 3.8)")).toBe(2);
      expect(evalFormula("RANDBETWEEN(1.2, 3.8)")).toBe(3);
    });

    it("supports localized French random helpers", () => {
      vi.spyOn(Math, "random").mockReturnValueOnce(0.25).mockReturnValueOnce(0.75);

      expect(evalFormula("ALEA()", {}, { decimalSeparator: "," })).toBeCloseTo(0.25);
      expect(
        evalFormula("ALEA.ENTRE.BORNES(1,2;3,8)", {}, { decimalSeparator: "," }),
      ).toBe(3);
    });

    it("BASE and DECIMAL convert values across radices", () => {
      expect(evalFormula("BASE(255, 16)")).toBe("FF");
      expect(evalFormula("BASE(15, 2, 10)")).toBe("0000001111");
      expect(evalFormula("BASE(16.9, 2)")).toBe("10000");
      expect(evalFormula('DECIMAL("ff", 16)')).toBe(255);
      expect(evalFormula("DECIMAL(111, 2)")).toBe(7);
      expect(evalFormula('DECIMAL("zap", 36)')).toBe(45745);
    });

    it("supports localized French BASE and DECIMAL", () => {
      expect(evalFormula("BASE(31;16)", {}, { decimalSeparator: "," })).toBe("1F");
      expect(evalFormula('DECIMAL("1F";16)', {}, { decimalSeparator: "," })).toBe(31);
    });

    it("ROMAN and ARABIC convert between Arabic and Roman numerals", () => {
      expect(evalFormula("ROMAN(499, 0)")).toBe("CDXCIX");
      expect(evalFormula("ROMAN(499, 1)")).toBe("LDVLIV");
      expect(evalFormula("ROMAN(499, 2)")).toBe("XDIX");
      expect(evalFormula("ROMAN(499, 3)")).toBe("VDIV");
      expect(evalFormula("ROMAN(499, 4)")).toBe("ID");
      expect(evalFormula("ROMAN(499, TRUE)")).toBe("CDXCIX");
      expect(evalFormula("ROMAN(499, FALSE)")).toBe("ID");
      expect(evalFormula('ARABIC("mxmvii")')).toBe(1997);
      expect(evalFormula('ARABIC("ID")')).toBe(499);
      expect(evalFormula('ARABIC("-MMXI")')).toBe(-2011);
      expect(evalFormula('ARABIC("")')).toBe(0);
    });

    it("supports localized French Roman helpers", () => {
      expect(evalFormula("ROMAIN(499;4)", {}, { decimalSeparator: "," })).toBe("ID");
      expect(evalFormula('CHIFFRE.ARABE("ID")', {}, { decimalSeparator: "," })).toBe(499);
    });

    it("returns spreadsheet errors for invalid random, radix, and Roman conversion inputs", () => {
      let result = evalFormula("RANDBETWEEN(4.2, 4.8)");
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.NUM);

      result = evalFormula("BASE(-1, 2)");
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.NUM);

      result = evalFormula('DECIMAL("2", 2)');
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.NUM);

      result = evalFormula("ROMAN(4000)");
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);

      result = evalFormula("ARABIC(42)");
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);
    });

    it("T and N follow spreadsheet scalar conversion rules", () => {
      expect(evalFormula('T("hello")')).toBe("hello");
      expect(evalFormula("T(42)")).toBe("");
      expect(evalFormula("N(TRUE)")).toBe(1);
      expect(evalFormula("N(FALSE)")).toBe(0);
      expect(evalFormula('N("42")')).toBe(0);
      expect(evalFormula("N(A1)")).toBe(0);
    });

    it("ISNUMBER, ISTEXT, and ISBLANK", () => {
      expect(evalFormula("ISNUMBER(1+2)")).toBe(true);
      expect(evalFormula('ISTEXT("hello")')).toBe(true);
      expect(evalFormula("ISBLANK(A1)")).toBe(true);
      expect(evalFormula('ISNUMBER("hello")')).toBe(false);
    });

    it("DATE, TIME, YEAR, MONTH, and DAY", () => {
      expect(evalFormula("DATE(2024, 1, 2)")).toBe(45293);
      expect(evalFormula("TIME(27, 4, 5)")).toBeCloseTo((3 * 3600 + 4 * 60 + 5) / 86400);
      expect(evalFormula("YEAR(DATE(2024, 1, 2))")).toBe(2024);
      expect(evalFormula("MONTH(DATE(2024, 1, 2))")).toBe(1);
      expect(evalFormula("DAY(DATE(2024, 1, 2))")).toBe(2);

      const result = evalFormula("TIME(32768, 0, 0)");
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.NUM);
    });

    it("VALUE parses localized numeric and temporal text", () => {
      expect(
        evalFormula(
          'VALUE("1.234,5")',
          {},
          {},
          {
            locale: "fr-FR",
            decimalSeparator: ",",
            thousandsSeparator: ".",
          },
        ),
      ).toBe(1234.5);
      expect(
        evalFormula(
          'VALUE("02/01/2024 15:04:05")',
          {},
          {},
          {
            locale: "en-GB",
          },
        ),
      ).toBeCloseTo(
        buildDateSerial(2024, 1, 2) + buildTimeSerial(15, 4, 5),
      );
    });

    it("DATEVALUE and TIMEVALUE split localized date-time text", () => {
      expect(
        evalFormula(
          'DATEVALUE("02/01/2024 15:04:05")',
          {},
          {},
          {
            locale: "en-GB",
          },
        ),
      ).toBe(buildDateSerial(2024, 1, 2));
      expect(
        evalFormula(
          'TIMEVALUE("02/01/2024 15:04:05")',
          {},
          {},
          {
            locale: "en-GB",
          },
        ),
      ).toBeCloseTo(buildTimeSerial(15, 4, 5));
      expect(
        evalFormula(
          'TIMEVALUE("02/01/2024")',
          {},
          {},
          {
            locale: "en-GB",
          },
        ),
      ).toBe(0);
    });

    it("DATEVALUE rejects time-only text", () => {
      const result = evalFormula('DATEVALUE("15:04:05")');
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);
    });

    it("TODAY and NOW use the evaluation clock, including French aliases", () => {
      const now = new Date("2024-01-02T15:04:05Z");
      const expectedToday = buildDateSerial(
        now.getFullYear(),
        now.getMonth() + 1,
        now.getDate(),
      );
      const expectedNow = expectedToday + buildTimeSerial(
        now.getHours(),
        now.getMinutes(),
        now.getSeconds(),
      );

      expect(evalFormula("TODAY()", {}, {}, { now })).toBe(expectedToday);
      expect(evalFormula("NOW()", {}, {}, { now })).toBe(expectedNow);
      expect(
        evalFormula(
          "AUJOURDHUI()",
          {},
          { decimalSeparator: "," },
          { now },
        ),
      ).toBe(expectedToday);
      expect(
        evalFormula(
          "MAINTENANT()",
          {},
          { decimalSeparator: "," },
          { now },
        ),
      ).toBe(expectedNow);
    });

    it("HOUR, MINUTE, SECOND, and WEEKDAY", () => {
      const dateTime = "DATE(2024, 1, 1) + TIME(13, 4, 5)";
      expect(evalFormula(`HOUR(${dateTime})`)).toBe(13);
      expect(evalFormula(`MINUTE(${dateTime})`)).toBe(4);
      expect(evalFormula(`SECOND(${dateTime})`)).toBe(5);
      expect(evalFormula("WEEKDAY(DATE(2024, 1, 1))")).toBe(2);
      expect(evalFormula("WEEKDAY(DATE(2024, 1, 1), 2)")).toBe(1);
      expect(evalFormula("WEEKDAY(DATE(2024, 1, 1), 3)")).toBe(0);
    });

    it("evaluates scalar date expansion helpers", () => {
      const start = buildDateSerial(2001, 6, 1);
      const end = buildDateSerial(2002, 8, 15);

      expect(evalFormula("DAYS(DATE(2024, 1, 10), DATE(2024, 1, 1))")).toBe(9);
      expect(evalFormula("EDATE(DATE(2024, 1, 31), 1)")).toBe(buildDateSerial(2024, 2, 29));
      expect(evalFormula("EOMONTH(DATE(2024, 1, 15), 1)")).toBe(buildDateSerial(2024, 2, 29));
      expect(evalFormula('DATEDIF(DATE(2001, 6, 1), DATE(2002, 8, 15), "Y")')).toBe(1);
      expect(evalFormula('DATEDIF(DATE(2001, 6, 1), DATE(2002, 8, 15), "M")')).toBe(14);
      expect(evalFormula('DATEDIF(DATE(2001, 6, 1), DATE(2002, 8, 15), "D")')).toBe(end - start);
      expect(evalFormula('DATEDIF(DATE(2001, 6, 1), DATE(2002, 8, 15), "YM")')).toBe(2);
      expect(evalFormula('DATEDIF(DATE(2001, 6, 1), DATE(2002, 8, 15), "MD")')).toBe(14);
      expect(evalFormula('DATEDIF(DATE(2001, 6, 1), DATE(2002, 8, 15), "YD")')).toBe(75);
      expect(evalFormula("WEEKNUM(DATE(2021, 1, 1))")).toBe(1);
      expect(evalFormula("WEEKNUM(DATE(2021, 1, 1), 21)")).toBe(53);
      expect(evalFormula("ISOWEEKNUM(DATE(2021, 1, 1))")).toBe(53);
    });

    it("matches an independent oracle across every canonical 1900 month/day overflow that stays on or after serial 1", () => {
      const context = makeContext();
      const mismatches: string[] = [];

      // For month values 1..12, the 1900-compat branch should behave like a
      // direct serial computation in Excel's fake 366-day 1900 calendar:
      // month_start_serial + day - 1.  Sweep every day under/overflow that
      // still lands on or after serial 1, plus substantial overflow into 1901.
      const dayMax = 400;

      outer: for (let month = 1; month <= 12; month += 1) {
        const monthStartSerial = EXCEL_1900_MONTH_START_SERIALS[month - 1];
        const dayMin = 2 - monthStartSerial;
        for (let day = dayMin; day <= dayMax; day += 1) {
          const actual = unwrapCellValue(evaluate(dateCallNode(1900, month, day), context));
          const expected = monthStartSerial + day - 1;
          if (actual !== expected) {
            const renderedActual = actual instanceof SpreadsheetError ? actual.type : String(actual);
            mismatches.push(
              `DATE(1900,${month},${day}) => ${renderedActual}, expected ${expected}`,
            );
            if (mismatches.length >= 10) {
              break outer;
            }
          }
        }
      }

      expect(mismatches).toEqual([]);
    });

    it("supports localized French scalar date helpers", () => {
      expect(evalFormula("JOURS(DATE(2024;1;10);DATE(2024;1;1))", {}, { decimalSeparator: "," })).toBe(9);
      expect(evalFormula("MOIS.DECALER(DATE(2024;1;31);1)", {}, { decimalSeparator: "," })).toBe(buildDateSerial(2024, 2, 29));
      expect(evalFormula("FIN.MOIS(DATE(2024;1;15);1)", {}, { decimalSeparator: "," })).toBe(buildDateSerial(2024, 2, 29));
      expect(evalFormula("NO.SEMAINE(DATE(2021;1;1);21)", {}, { decimalSeparator: "," })).toBe(53);
      expect(evalFormula("NO.SEMAINE.ISO(DATE(2021;1;1))", {}, { decimalSeparator: "," })).toBe(53);
    });

    it("evaluates business-date helpers with holiday ranges and YEARFRAC bases", () => {
      const holidays = {
        "0,1": buildDateSerial(2024, 1, 3),
        "1,1": buildDateSerial(2024, 1, 8),
      };

      expect(evalFormula("WORKDAY(DATE(2024, 1, 1), 5, B1:B2)", holidays))
        .toBe(buildDateSerial(2024, 1, 10));
      expect(evalFormula("WORKDAY(DATE(2024, 1, 10), -5, B1:B2)", holidays))
        .toBe(buildDateSerial(2024, 1, 1));
      expect(evalFormula("NETWORKDAYS(DATE(2024, 1, 1), DATE(2024, 1, 10), B1:B2)", holidays))
        .toBe(6);
      expect(evalFormula("NETWORKDAYS(DATE(2024, 1, 10), DATE(2024, 1, 1), B1:B2)", holidays))
        .toBe(-6);
      expect(evalFormula("YEARFRAC(DATE(2012, 1, 1), DATE(2012, 7, 30))"))
        .toBeCloseTo(0.5805555556, 10);
      expect(evalFormula("YEARFRAC(DATE(2012, 1, 1), DATE(2012, 7, 30), 1)"))
        .toBeCloseTo(0.5765027322, 10);
      expect(evalFormula("YEARFRAC(DATE(2012, 1, 1), DATE(2012, 7, 30), 3)"))
        .toBeCloseTo(0.5780821918, 10);
      expect(evalFormula("YEARFRAC(DATE(2024, 1, 31), DATE(2024, 2, 29), 4)"))
        .toBeCloseTo(29 / 360, 10);
    });

    it("supports localized French business-date helpers", () => {
      const holidays = {
        "0,1": buildDateSerial(2024, 1, 3),
        "1,1": buildDateSerial(2024, 1, 8),
      };

      expect(
        evalFormula(
          "SERIE.JOUR.OUVRE(DATE(2024;1;1);5;B1:B2)",
          holidays,
          { decimalSeparator: "," },
        ),
      ).toBe(buildDateSerial(2024, 1, 10));
      expect(
        evalFormula(
          "NB.JOURS.OUVRES(DATE(2024;1;1);DATE(2024;1;10);B1:B2)",
          holidays,
          { decimalSeparator: "," },
        ),
      ).toBe(6);
      expect(
        evalFormula(
          "FRACTION.ANNEE(DATE(2012;1;1);DATE(2012;7;30);1)",
          {},
          { decimalSeparator: "," },
        ),
      ).toBeCloseTo(0.5765027322, 10);
    });

    it("evaluates DAYS360, the INTL business-date helpers, and EPOCHTODATE", () => {
      const holidays = {
        "0,1": buildDateSerial(2024, 1, 3),
        "1,1": buildDateSerial(2024, 1, 8),
      };
      const secondsPerDay = 24 * 60 * 60;

      expect(evalFormula("DAYS360(DATE(2011, 1, 1), DATE(2011, 12, 31))")).toBe(360);
      expect(evalFormula("DAYS360(DATE(2024, 1, 31), DATE(2024, 2, 29), 1)")).toBe(29);
      expect(evalFormula("WORKDAY.INTL(DATE(2024, 1, 1), 5, 11, B1:B2)", holidays))
        .toBe(buildDateSerial(2024, 1, 9));
      expect(
        evalFormula('NETWORKDAYS.INTL(DATE(2024, 1, 1), DATE(2024, 1, 10), "0000011", B1:B2)', holidays),
      ).toBe(6);
      expect(evalFormula("NETWORKDAYS.INTL(DATE(2024, 1, 1), DATE(2024, 1, 10), 11, B1:B2)", holidays))
        .toBe(7);
      expect(evalFormula("EPOCHTODATE(0, 2)")).toBe(buildDateSerial(1970, 1, 1));
      expect(evalFormula("EPOCHTODATE(1655906710)"))
        .toBeCloseTo(buildDateSerial(2022, 6, 22) + (((14 * 3600) + (5 * 60) + 10) / secondsPerDay), 10);
      expect(evalFormula("EPOCHTODATE(1655906568893, 2)"))
        .toBeCloseTo(buildDateSerial(2022, 6, 22) + (((14 * 3600) + (2 * 60) + 48.893) / secondsPerDay), 10);
      expect(evalFormula("EPOCHTODATE(1656356678000410, 3)"))
        .toBeCloseTo(buildDateSerial(2022, 6, 27) + (((19 * 3600) + (4 * 60) + 38) / secondsPerDay), 10);
    });

    it("supports localized French DAYS360 and INTL business-date helpers", () => {
      const holidays = {
        "0,1": buildDateSerial(2024, 1, 3),
        "1,1": buildDateSerial(2024, 1, 8),
      };

      expect(
        evalFormula(
          "JOURS360(DATE(2011;1;1);DATE(2011;12;31))",
          {},
          { decimalSeparator: "," },
        ),
      ).toBe(360);
      expect(
        evalFormula(
          "SERIE.JOUR.OUVRE.INTL(DATE(2024;1;1);5;11;B1:B2)",
          holidays,
          { decimalSeparator: "," },
        ),
      ).toBe(buildDateSerial(2024, 1, 9));
      expect(
        evalFormula(
          'NB.JOURS.OUVRES.INTL(DATE(2024;1;1);DATE(2024;1;10);"0000011";B1:B2)',
          holidays,
          { decimalSeparator: "," },
        ),
      ).toBe(6);
      expect(evalFormula("EPOCHTODATE(0;2)", {}, { decimalSeparator: "," }))
        .toBe(buildDateSerial(1970, 1, 1));
    });

    it("returns #NUM! for invalid scalar date domains", () => {
      let result = evalFormula('DATEDIF(DATE(2024, 2, 1), DATE(2024, 1, 1), "D")');
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.NUM);

      result = evalFormula("WEEKNUM(DATE(2024, 1, 1), 99)");
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.NUM);

      result = evalFormula("YEARFRAC(DATE(2024, 1, 1), DATE(2024, 1, 10), 9)");
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.NUM);

      result = evalFormula("WORKDAY.INTL(DATE(2024, 1, 1), 5, 0)");
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.NUM);

      // Per MS docs, "1111111" means every day is a weekend → 0 business days (not an error).
      result = evalFormula('NETWORKDAYS.INTL(DATE(2024, 1, 1), DATE(2024, 1, 10), "1111111")');
      expect(result).toBe(0);

      result = evalFormula("EPOCHTODATE(-1)");
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.NUM);

      result = evalFormula("EPOCHTODATE(1, 9)");
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.NUM);
    });

    it("COUNTA counts any non-empty value, including empty text and errors", () => {
      const cells = {
        "0,0": 1,
        "1,0": null,
        "2,0": "",
        "3,0": new SpreadsheetError(ErrorType.REF),
        "4,0": false,
      };
      expect(evalFormula("COUNTA(A1:A5)", cells)).toBe(4);
    });

    it("COUNTBLANK counts empty cells and empty text", () => {
      const cells = {
        "0,0": null,
        "1,0": "",
        "2,0": 0,
        "3,0": false,
      };
      expect(evalFormula("COUNTBLANK(A1:A4)", cells)).toBe(2);
    });

    it("localized French COUNTBLANK resolves dotted names", () => {
      const cells = {
        "1,0": "",
      };
      expect(evalFormula("NB.VIDE(A1:A3)", cells, { decimalSeparator: "," })).toBe(3);
    });

    it("PRODUCT multiplies numeric values and ignores non-numeric references", () => {
      const cells = {
        "0,0": 3,
        "1,0": "hello",
        "2,0": null,
      };
      expect(evalFormula("PRODUCT(A1:A3, 2)", cells)).toBe(6);
    });

    it("SUMIF, COUNTIF, and AVERAGEIF apply single criteria", () => {
      const cells = {
        "0,0": 1,
        "1,0": 3,
        "2,0": 5,
        "3,0": 7,
        "0,1": 10,
        "1,1": 20,
        "2,1": 30,
        "3,1": 40,
      };
      expect(evalFormula('SUMIF(A1:A4, ">3", B1:B4)', cells)).toBe(70);
      expect(evalFormula('COUNTIF(A1:A4, ">=3")', cells)).toBe(3);
      expect(evalFormula('AVERAGEIF(B1:B4, ">15")', cells)).toBe(30);
    });

    it("criteria functions support wildcards, blanks, and criteria references", () => {
      const cells = {
        "0,0": "apples",
        "1,0": "apricots",
        "2,0": "bananas",
        "3,0": null,
        "0,1": 1,
        "1,1": 2,
        "2,1": 3,
        "3,1": 4,
        "0,2": "ap*",
      };
      expect(evalFormula('COUNTIF(A1:A4, "ap*")', cells)).toBe(2);
      expect(evalFormula('COUNTIF(A1:A4, "")', cells)).toBe(1);
      expect(evalFormula("COUNTIF(A1:A4, C1)", cells)).toBe(2);
      expect(evalFormula('SUMIF(A1:A4, "ap*", B1:B4)', cells)).toBe(3);
    });

    it("SUMIFS, COUNTIFS, and AVERAGEIFS apply multiple criteria", () => {
      const cells = {
        "0,0": "Apples",
        "1,0": "Apples",
        "2,0": "Bananas",
        "3,0": "Carrots",
        "0,1": "Tom",
        "1,1": "Sarah",
        "2,1": "Tom",
        "3,1": "Tom",
        "0,2": 5,
        "1,2": 4,
        "2,2": 22,
        "3,2": 10,
      };
      expect(evalFormula('SUMIFS(C1:C4, A1:A4, "A*", B1:B4, "Tom")', cells)).toBe(5);
      expect(evalFormula('COUNTIFS(A1:A4, "A*", B1:B4, "Tom")', cells)).toBe(1);
      expect(evalFormula('AVERAGEIFS(C1:C4, B1:B4, "Tom", C1:C4, ">6")', cells)).toBe(16);
    });

    it("SUMIF and AVERAGEIF align optional result ranges from their top-left cell", () => {
      const cells = {
        "0,0": 1,
        "1,0": 2,
        "2,0": 3,
        "0,1": 10,
        "1,1": 20,
        "2,1": 30,
      };
      expect(evalFormula('SUMIF(A1:A3, ">1", B1)', cells)).toBe(50);
      expect(evalFormula('AVERAGEIF(A1:A3, ">1", B1)', cells)).toBe(25);
    });

    it("SUBTOTAL dispatches to supported aggregate functions", () => {
      const cells = {
        "0,0": 1,
        "1,0": 2,
        "2,0": 3,
        "3,0": null,
        "4,0": "hello",
      };
      const expectations = [
        [1, 2],
        [2, 3],
        [3, 4],
        [4, 3],
        [5, 1],
        [6, 6],
        [7, 1],
        [8, Math.sqrt(2 / 3)],
        [9, 6],
        [10, 1],
        [11, 2 / 3],
      ] as const;

      for (const [functionNum, expected] of expectations) {
        expect(evalFormula(`SUBTOTAL(${functionNum}, A1:A5)`, cells)).toBeCloseTo(expected);
        expect(evalFormula(`SUBTOTAL(${functionNum + 100}, A1:A5)`, cells)).toBeCloseTo(expected);
      }
    });

    it("AGGREGATE can ignore errors for supported functions", () => {
      const cells = {
        "0,0": 1,
        "1,0": new SpreadsheetError(ErrorType.NA),
        "2,0": 3,
      };
      expect(evalFormula("AGGREGATE(9, 6, A1:A3)", cells)).toBe(4);
      const result = evalFormula("AGGREGATE(9, 4, A1:A3)", cells);
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.NA);
    });

    it("AGGREGATE dispatches to every supported function code", () => {
      const cells = {
        "0,0": 1,
        "1,0": 2,
        "2,0": 2,
        "3,0": 4,
        "4,0": 5,
        "5,0": null,
        "6,0": "hello",
      };
      const expectations = [
        [1, 2.8],
        [2, 5],
        [3, 6],
        [4, 5],
        [5, 1],
        [6, 80],
        [7, Math.sqrt(2.7)],
        [8, Math.sqrt(2.16)],
        [9, 14],
        [10, 2.7],
        [11, 2.16],
        [12, 2],
        [13, 2],
        [14, 4, 2],
        [15, 2, 2],
        [16, 4, 0.75],
        [17, 4, 3],
        [18, 4.5, 0.75],
        [19, 4.5, 3],
      ] as const;

      for (const [functionNum, expected, extraArg] of expectations) {
        const formula = extraArg === undefined
          ? `AGGREGATE(${functionNum}, 6, A1:A7)`
          : `AGGREGATE(${functionNum}, 6, A1:A7, ${extraArg})`;
        expect(evalFormula(formula, cells)).toBeCloseTo(expected);
      }
    });

    it("SUBTOTAL and AGGREGATE can ignore nested aggregate formulas inside references", () => {
      const cells = {
        "0,0": 1,
        "1,0": 2,
        "2,0": 3,
        "3,0": 6,
      };
      const cellInputs = {
        "3,0": "=SUBTOTAL(9,A1:A3)",
      };

      expect(evalFormula("SUBTOTAL(9, A1:A4)", cells, {}, { cellInputs })).toBe(6);
      expect(evalFormula("AGGREGATE(9, 0, A1:A4)", cells, {}, { cellInputs })).toBe(6);
      expect(evalFormula("AGGREGATE(9, 4, A1:A4)", cells, {}, { cellInputs })).toBe(12);
    });

    it("SUBTOTAL and AGGREGATE honor filtered and hidden rows for reference arguments", () => {
      const cells = {
        "0,0": 1,
        "1,0": 2,
        "2,0": 3,
        "3,0": 4,
      };
      const visibility = {
        filteredRows: [2],
        hiddenRows: [1],
      };

      expect(evalFormula("SUBTOTAL(9, A1:A4)", cells, {}, visibility)).toBe(7);
      expect(evalFormula("SUBTOTAL(109, A1:A4)", cells, {}, visibility)).toBe(5);
      expect(evalFormula("SUBTOTAL(7, A1:A4)", cells, {}, visibility)).toBeCloseTo(Math.sqrt(7 / 3));
      expect(evalFormula("SUBTOTAL(107, A1:A4)", cells, {}, visibility)).toBeCloseTo(Math.sqrt(4.5));
      expect(evalFormula("SUBTOTAL(10, A1:A4)", cells, {}, visibility)).toBeCloseTo(7 / 3);
      expect(evalFormula("SUBTOTAL(110, A1:A4)", cells, {}, visibility)).toBeCloseTo(4.5);
      expect(evalFormula("AGGREGATE(9, 5, A1:A4)", cells, {}, visibility)).toBe(5);
      expect(evalFormula("AGGREGATE(15, 5, A1:A4, 2)", cells, {}, visibility)).toBe(4);
      expect(evalFormula("AGGREGATE(9, 4, A1:A4)", cells, {}, visibility)).toBe(10);
    });

    it("SUBTOTAL rejects invalid 100-series function numbers", () => {
      const result = evalFormula("SUBTOTAL(112, A1:A3)", {
        "0,0": 1,
        "1,0": 2,
        "2,0": 3,
      });

      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);
    });

    it("localized French criteria and subtotal function names resolve", () => {
      const cells = {
        "0,0": "pommes",
        "1,0": "poires",
        "2,0": "pomelos",
        "0,1": 10,
        "1,1": 20,
        "2,1": 30,
      };
      expect(evalFormula('SOMME.SI(A1:A3;"po*";B1:B3)', cells, { decimalSeparator: "," })).toBe(60);
      expect(evalFormula('NB.SI(A1:A3;"po*")', cells, { decimalSeparator: "," })).toBe(3);
      expect(evalFormula('MOYENNE.SI(B1:B3;">15")', cells, { decimalSeparator: "," })).toBe(25);
      expect(evalFormula('SOUS.TOTAL(9;B1:B3)', cells, { decimalSeparator: "," })).toBe(60);
      expect(evalFormula('AGREGAT(9;6;B1:B3)', cells, { decimalSeparator: "," })).toBe(60);
    });

    it("CLEAN strips ASCII control characters", () => {
      expect(evalFormula('CLEAN("a' + "\u0000" + 'b' + "\u0007" + 'c")')).toBe("abc");
    });

    it("PROPER capitalizes letters after non-letter separators", () => {
      expect(evalFormula('PROPER("2-way STREET")')).toBe("2-Way Street");
    });

    it("REPT repeats text with truncated repeat counts", () => {
      expect(evalFormula('REPT("ab", 3.8)')).toBe("ababab");
      expect(evalFormula('REPT("ab", 0)')).toBe("");
    });

    it("ISERROR, ISERR, ISNA, ISLOGICAL, ISNONTEXT, and TYPE", () => {
      expect(evalFormula('ISERROR(FIND("x", "abc"))')).toBe(true);
      expect(evalFormula('ISERR(FIND("x", "abc"))')).toBe(true);
      expect(evalFormula("ISNA(NA())")).toBe(true);
      expect(evalFormula("ISERR(NA())")).toBe(false);
      expect(evalFormula("ISLOGICAL(TRUE)")).toBe(true);
      expect(evalFormula("ISNONTEXT(A1)")).toBe(true);
      expect(evalFormula('TYPE("hello")')).toBe(2);
      expect(evalFormula("TYPE(TRUE)")).toBe(4);
      expect(evalFormula('TYPE(FIND("x", "abc"))')).toBe(16);
      expect(evalFormula("TYPE(NA())")).toBe(16);
      expect(evalFormula("TYPE(A1:B2)")).toBe(64);
    });

    it("validates text length and start arguments", () => {
      let result = evalFormula('LEFT("abc", -1)');
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);

      result = evalFormula('RIGHT("abc", -1)');
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);

      result = evalFormula('MID("abc", 0, 1)');
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);
    });

    it("COUNT counts direct scalar expressions but ignores text and error references", () => {
      const cells = {
        "0,0": "7",
        "1,0": 4,
        "2,0": new SpreadsheetError(ErrorType.NA),
      };

      expect(evalFormula('COUNT(NOT(FALSE), "1"&"2", CONCAT("3","4"), A1, A2, A3)', cells))
        .toBe(4);
    });

    it("COUNT ignores direct errors and error values inside references", () => {
      const cells = {
        "0,0": new SpreadsheetError(ErrorType.NA),
        "1,0": 9,
        "2,0": "4",
      };

      expect(evalFormula("COUNT(NA(), A1:A3)", cells)).toBe(1);
    });

    it("COUNT recognizes direct numeric and temporal text expressions but not referenced text", () => {
      const cells = {
        "0,0": "1234.5",
        "1,0": "02/01/2024",
      };

      expect(
        evalFormula(
          'COUNT("1234.5", "02/01/2024", A1:A2)',
          cells,
          {},
          { locale: "en-GB" },
        ),
      ).toBe(2);
    });

    it("evaluates lookup and reference helpers against ranges", () => {
      const cells = {
        "0,0": "Key",
        "0,1": "Value",
        "1,0": "apples",
        "1,1": 10,
        "2,0": "bananas",
        "2,1": 20,
        "3,0": "carrots",
        "3,1": 30,
        "5,0": 1,
        "5,1": 3,
        "5,2": 5,
        "5,3": 9,
        "7,0": "Q1",
        "7,1": "Q2",
        "7,2": "Q3",
        "8,0": 100,
        "8,1": 125,
        "8,2": 150,
      };

      expect(evalFormula("CHOOSE(2, 10, 20, 30)", cells)).toBe(20);
      expect(evalFormula("ROW()", cells, {}, { currentCell: { row: 4, col: 3 } })).toBe(5);
      expect(evalFormula("COLUMN()", cells, {}, { currentCell: { row: 4, col: 3 } })).toBe(4);
      // ROW/COLUMN spill a vertical/horizontal array for multi-cell references
      // (conformity contract: batch-5 ROW/COLUMN audit cases).
      {
        const rowResult = evaluate(parse(tokenize("ROW(B3:C4)")), makeContext(cells));
        expect(isArrayValue(rowResult)).toBe(true);
        if (isArrayValue(rowResult)) {
          expect(unwrapMatrix(rowResult.values)).toEqual([[3], [4]]);
        }
        const colResult = evaluate(parse(tokenize("COLUMN(B3:C4)")), makeContext(cells));
        expect(isArrayValue(colResult)).toBe(true);
        if (isArrayValue(colResult)) {
          expect(unwrapMatrix(colResult.values)).toEqual([[2, 3]]);
        }
      }
      expect(evalFormula("ROWS(B3:C4)", cells)).toBe(2);
      expect(evalFormula("COLUMNS(B3:C4)", cells)).toBe(2);
      expect(evalFormula("INDEX(A2:B4, 2, 2)", cells)).toBe(20);
      expect(evalFormula('MATCH("bananas", A2:A4, 0)', cells)).toBe(2);
      expect(evalFormula("MATCH(6, A6:D6, 1)", cells)).toBe(3);
      expect(evalFormula('VLOOKUP("carrots", A2:B4, 2, FALSE)', cells)).toBe(30);
      expect(evalFormula('HLOOKUP("Q2", A8:C9, 2, FALSE)', cells)).toBe(125);
      expect(evalFormula('XMATCH("bananas", A2:A4)', cells)).toBe(2);
      expect(evalFormula('XLOOKUP("carrots", A2:A4, B2:B4)', cells)).toBe(30);
      expect(evalFormula("XMATCH(6, A6:D6, 1)", cells)).toBe(4);
      expect(evalFormula("XLOOKUP(6, A6:D6, A9:D9, \"missing\", -1)", cells)).toBe(150);
      expect(evalFormula('INDIRECT("R1C1",FALSE)', cells)).toBe("Key");
    });

    it("lifts scalar lookup selectors while keeping lookup data aggregate-only", () => {
      const cells = {
        "0,0": 15,
        "1,0": 20,
        "2,0": 35,
        "0,1": 1,
        "1,1": 0,
        "2,1": 1,
        "0,3": 10,
        "1,3": 20,
        "2,3": 30,
        "3,3": 40,
        "4,3": 50,
        "4,0": "bananas",
        "5,0": "bananas",
        "4,1": 0,
        "5,1": 0,
        "4,2": 1,
        "5,2": -1,
        "4,4": "apples",
        "5,4": "bananas",
        "6,4": "bananas",
        "7,4": "carrots",
        "7,0": 10,
        "8,0": 35,
        "9,0": 40,
        "7,1": 2,
        "8,1": 2,
        "9,1": 1,
        "7,2": false,
        "8,2": true,
        "9,2": false,
        "9,4": 10,
        "9,5": 100,
        "10,4": 20,
        "10,5": 200,
        "11,4": 30,
        "11,5": 300,
        "12,4": 40,
        "12,5": 400,
        "13,4": 50,
        "13,5": 500,
        "11,0": 10,
        "12,0": 35,
        "13,0": 40,
        "11,1": 2,
        "12,1": 2,
        "13,1": 1,
        "11,2": false,
        "12,2": true,
        "13,2": false,
        "6,5": 10,
        "6,6": 20,
        "6,7": 30,
        "6,8": 40,
        "6,9": 50,
        "7,5": 100,
        "7,6": 200,
        "7,7": 300,
        "7,8": 400,
        "7,9": 500,
        "15,0": 1,
        "16,0": 2,
        "17,0": 3,
        "15,1": 1,
        "16,1": 2,
        "17,1": 3,
        "15,2": 1,
        "16,2": 4,
        "17,2": 2,
        "15,3": true,
        "16,3": true,
        "17,3": false,
        "15,4": "Sheet One",
        "16,4": "Sheet2",
        "17,4": "Main",
      };
      const context = makeContext(cells);

      const matchResult = evaluate(parse(tokenize("MATCH(A1:A3,D1:D5,B1:B3)")), context);
      expect(isArrayValue(matchResult)).toBe(true);
      if (!isArrayValue(matchResult)) {
        throw new Error("Expected a computed array result");
      }
      expect(unwrapMatrix(matchResult.values)).toEqual([[1], [2], [3]]);

      const xMatchResult = evaluate(parse(tokenize("XMATCH(A5:A6,E5:E8,B5:B6,C5:C6)")), context);
      expect(isArrayValue(xMatchResult)).toBe(true);
      if (!isArrayValue(xMatchResult)) {
        throw new Error("Expected a computed array result");
      }
      expect(unwrapMatrix(xMatchResult.values)).toEqual([[2], [3]]);

      const xMatchDefaultResult = evaluate(
        parse(tokenize("XMATCH(A1:A2,D1:D4)")),
        makeContext({
          "0,0": "bananas",
          "1,0": "carrots",
          "0,3": "apples",
          "1,3": "bananas",
          "2,3": "bananas",
          "3,3": "carrots",
        }),
      );
      expect(isArrayValue(xMatchDefaultResult)).toBe(true);
      if (!isArrayValue(xMatchDefaultResult)) {
        throw new Error("Expected a computed array result");
      }
      expect(unwrapMatrix(xMatchDefaultResult.values)).toEqual([[2], [4]]);

      const vLookupResult = evaluate(
        parse(tokenize("VLOOKUP(A8:A10,E10:F14,B8:B10,C8:C10)")),
        context,
      );
      expect(isArrayValue(vLookupResult)).toBe(true);
      if (!isArrayValue(vLookupResult)) {
        throw new Error("Expected a computed array result");
      }
      expect(unwrapMatrix(vLookupResult.values)).toEqual([[100], [300], [40]]);

      const hLookupResult = evaluate(
        parse(tokenize("HLOOKUP(A12:A14,F7:J8,B12:B14,C12:C14)")),
        context,
      );
      expect(isArrayValue(hLookupResult)).toBe(true);
      if (!isArrayValue(hLookupResult)) {
        throw new Error("Expected a computed array result");
      }
      expect(unwrapMatrix(hLookupResult.values)).toEqual([[100], [300], [40]]);

      const addressResult = evaluate(
        parse(tokenize("ADDRESS(A16:A18,B16:B18,C16:C18,D16:D18,E16:E18)")),
        context,
      );
      expect(isArrayValue(addressResult)).toBe(true);
      if (!isArrayValue(addressResult)) {
        throw new Error("Expected a computed array result");
      }
      expect(unwrapMatrix(addressResult.values)).toEqual([
        ["'Sheet One'!$A$1"],
        ["Sheet2!B2"],
        ["Main!R3C[3]"],
      ]);

      const vLookupDefaultResult = evaluate(
        parse(tokenize("VLOOKUP(A8:A10,E10:F14,B8:B10)")),
        context,
      );
      expect(isArrayValue(vLookupDefaultResult)).toBe(true);
      if (!isArrayValue(vLookupDefaultResult)) {
        throw new Error("Expected a computed array result");
      }
      expect(unwrapMatrix(vLookupDefaultResult.values)).toEqual([[100], [300], [40]]);

      const hLookupDefaultResult = evaluate(
        parse(tokenize("HLOOKUP(A12:A14,F7:J8,B12:B14)")),
        context,
      );
      expect(isArrayValue(hLookupDefaultResult)).toBe(true);
      if (!isArrayValue(hLookupDefaultResult)) {
        throw new Error("Expected a computed array result");
      }
      expect(unwrapMatrix(hLookupDefaultResult.values)).toEqual([[100], [300], [40]]);

      const addressDefaultResult = evaluate(
        parse(tokenize("ADDRESS(A16:A18,B16:B18)")),
        context,
      );
      expect(isArrayValue(addressDefaultResult)).toBe(true);
      if (!isArrayValue(addressDefaultResult)) {
        throw new Error("Expected a computed array result");
      }
      expect(unwrapMatrix(addressDefaultResult.values)).toEqual([
        ["$A$1"],
        ["$B$2"],
        ["$C$3"],
      ]);
    });

    it("lets downstream functions consume CHOOSE and INDEX reference results", () => {
      const cells = {
        "0,0": 1,
        "1,0": 2,
        "2,0": 3,
        "0,1": 10,
        "1,1": 20,
        "2,1": 30,
        "0,2": 100,
        "0,3": 125,
        "0,4": 150,
      };

      expect(evalFormula("SUM(CHOOSE(2, A1:A3, B1:B3))", cells)).toBe(60);
      expect(evalFormula("SUM(C1:CHOOSE(2, D1, E1))", cells)).toBe(375);
      // ROW on a multi-row reference-return (CHOOSE → B2:B3) spills an array.
      {
        const rowResult = evaluate(parse(tokenize("ROW(CHOOSE(2, A2:A3, B2:B3))")), makeContext(cells));
        expect(isArrayValue(rowResult)).toBe(true);
        if (isArrayValue(rowResult)) {
          expect(unwrapMatrix(rowResult.values)).toEqual([[2], [3]]);
        }
      }
      expect(evalFormula("ROWS(CHOOSE(2, A1:A2, B1:B3))", cells)).toBe(3);
      expect(evalFormula("SUM(INDEX(A1:B3, 0, 2))", cells)).toBe(60);
      expect(evalFormula("SUM(INDEX(A1:B3, 2))", cells)).toBe(22);
      expect(evalFormula("INDEX(C1:E1, 2)", cells)).toBe(125);
      expect(evalFormula("INDEX(B1:B3, 2)", cells)).toBe(20);
    });

    it("returns a reference result for whole-row or whole-column INDEX selections", () => {
      const cells = {
        "0,0": 1,
        "1,0": 2,
        "2,0": 3,
        "0,1": 10,
        "1,1": 20,
        "2,1": 30,
      };

      const result = evaluate(parse(tokenize("INDEX(A1:B3,0,2)")), makeContext(cells));
      expect(isReferenceValue(result)).toBe(true);
      if (!isReferenceValue(result)) {
        throw new Error("Expected a reference result");
      }
      expect(result.height).toBe(3);
      expect(result.width).toBe(1);
      expect(result.values.map((row) => unwrapCellValue(row[0] ?? null))).toEqual([10, 20, 30]);
    });

    it("returns computed array results for whole-row or whole-column INDEX selections over computed arrays", () => {
      const cells = {
        "0,0": 1,
        "0,1": 2,
        "0,2": 3,
        "1,0": 4,
        "1,1": 5,
        "1,2": 6,
        "2,0": 7,
        "2,1": 8,
        "2,2": 9,
      };

      const result = evaluate(parse(tokenize("INDEX(TAKE(A1:C3,2),0,2)")), makeContext(cells));
      expect(isArrayValue(result)).toBe(true);
      expect(isReferenceValue(result)).toBe(false);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      expect(unwrapMatrix(result.values)).toEqual([[2], [5]]);
    });

    it("returns computed array results for TAKE and lets downstream consumers read their shape", () => {
      const cells = {
        "0,0": 1,
        "0,1": 2,
        "0,2": 3,
        "1,0": 4,
        "1,1": 5,
        "1,2": 6,
        "2,0": 7,
        "2,1": 8,
        "2,2": 9,
      };

      const result = evaluate(parse(tokenize("TAKE(A1:C3,-2,2)")), makeContext(cells));
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      expect(result.height).toBe(2);
      expect(result.width).toBe(2);
      expect(result.values.map((row) => row.map((cell) => unwrapCellValue(cell ?? null)))).toEqual([
        [4, 5],
        [7, 8],
      ]);

      expect(evalFormula("ROWS(TAKE(A1:C3,2))", cells)).toBe(2);
      expect(evalFormula("SUM(TAKE(A1:C3,2))", cells)).toBe(21);
    });

    it("supports DROP, CHOOSECOLS, and CHOOSEROWS array shaping semantics", () => {
      const cells = {
        "0,0": 1,
        "0,1": 2,
        "0,2": 3,
        "1,0": 4,
        "1,1": 5,
        "1,2": 6,
        "2,0": 7,
        "2,1": 8,
        "2,2": 9,
      };

      expect(evalFormula("SUM(DROP(A1:C3,1,1))", cells)).toBe(28);
      expect(evalFormula("SUM(DROP(A1:C3,-1,-1))", cells)).toBe(12);
      expect(evalFormula("SUM(DROP(A1:C3,,1))", cells)).toBe(33);
      expect(evalFormula("SUM(CHOOSECOLS(A1:C3,3,1,3))", cells)).toBe(48);
      expect(evalFormula("COLUMNS(CHOOSECOLS(A1:C3,3,1,3))", cells)).toBe(3);
      expect(evalFormula("SUM(CHOOSEROWS(A1:C3,3,1))", cells)).toBe(30);
      expect(evalFormula("ROWS(CHOOSEROWS(A1:C3,-1,-2))", cells)).toBe(2);
      expect(evalFormula("SUM(TAKE(A1:C3,,2))", cells)).toBe(27);
      expect(evalFormula("ROWS(TAKE(A1:C3,,2))", cells)).toBe(3);
    });

    it("supports SEQUENCE defaults, omitted arguments, and downstream scalar consumers", () => {
      let result = evaluate(parse(tokenize("SEQUENCE(2,3,10,5)")), makeContext());
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      expect(unwrapMatrix(result.values)).toEqual([
        [10, 15, 20],
        [25, 30, 35],
      ]);

      result = evaluate(parse(tokenize("SEQUENCE(,4,,2)")), makeContext());
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      expect(unwrapMatrix(result.values)).toEqual([[1, 3, 5, 7]]);

      expect(evalFormula("SUM(SEQUENCE(3))")).toBe(6);
      expect(evalFormula("ROWS(SEQUENCE(,4))")).toBe(1);
      expect(evalFormula("COLUMNS(SEQUENCE(,4))")).toBe(4);
      expect(evalFormula("SUM(SEQUENCE(2,2,5,0))")).toBe(20);
    });

    it("supports TRANSPOSE orientation changes and downstream scalar consumers", () => {
      const cells = {
        "0,0": 1,
        "0,1": 2,
        "0,2": 3,
        "1,0": 4,
        "1,1": 5,
        "1,2": 6,
      };

      const result = evaluate(parse(tokenize("TRANSPOSE(A1:C2)")), makeContext(cells));
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      expect(unwrapMatrix(result.values)).toEqual([
        [1, 4],
        [2, 5],
        [3, 6],
      ]);

      expect(evalFormula("SUM(TRANSPOSE(A1:C2))", cells)).toBe(21);
      expect(evalFormula("ROWS(TRANSPOSE(A1:C2))", cells)).toBe(3);
      expect(evalFormula("COLUMNS(TRANSPOSE(A1:C2))", cells)).toBe(2);
    });

    it("supports HSTACK appends, padding, and downstream scalar consumers", () => {
      const cells = {
        "0,0": 1,
        "0,1": 2,
        "1,0": 3,
        "1,1": 4,
        "2,0": 5,
        "2,1": 6,
        "0,3": 10,
        "0,4": 20,
        "1,3": 30,
        "1,4": 40,
        "0,6": 100,
      };

      const result = evaluate(parse(tokenize("HSTACK(A1:B3,D1:E2,G1)")), makeContext(cells));
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }

      expect(unwrapMatrix([result.values[0] ?? []])).toEqual([[1, 2, 10, 20, 100]]);
      expect(unwrapMatrix([(result.values[1] ?? []).slice(0, 4)])).toEqual([[3, 4, 30, 40]]);
      expect(unwrapMatrix([(result.values[2] ?? []).slice(0, 2)])).toEqual([[5, 6]]);

      expect(result.values[1]?.[4]).toBeInstanceOf(SpreadsheetError);
      expect((result.values[1]?.[4] as SpreadsheetError).type).toBe(ErrorType.NA);
      expect(result.values[2]?.[2]).toBeInstanceOf(SpreadsheetError);
      expect((result.values[2]?.[2] as SpreadsheetError).type).toBe(ErrorType.NA);
      expect(result.values[2]?.[3]).toBeInstanceOf(SpreadsheetError);
      expect((result.values[2]?.[3] as SpreadsheetError).type).toBe(ErrorType.NA);
      expect(result.values[2]?.[4]).toBeInstanceOf(SpreadsheetError);
      expect((result.values[2]?.[4] as SpreadsheetError).type).toBe(ErrorType.NA);

      expect(evalFormula("SUM(HSTACK(A1:B2,D1:E2))", cells)).toBe(110);
      expect(evalFormula("ROWS(HSTACK(A1:B3,D1:E2,G1))", cells)).toBe(3);
      expect(evalFormula("COLUMNS(HSTACK(A1:B3,D1:E2,G1))", cells)).toBe(5);
    });

    it("supports VSTACK appends, padding, and downstream scalar consumers", () => {
      const cells = {
        "0,0": 1,
        "0,1": 2,
        "1,0": 3,
        "1,1": 4,
        "2,0": 5,
        "2,1": 6,
        "0,3": 10,
        "0,4": 20,
        "0,5": 30,
        "1,3": 40,
        "1,4": 50,
        "1,5": 60,
        "0,7": 100,
      };

      const result = evaluate(parse(tokenize("VSTACK(A1:B3,D1:F2,H1)")), makeContext(cells));
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }

      expect(unwrapMatrix([(result.values[0] ?? []).slice(0, 2)])).toEqual([[1, 2]]);
      expect(unwrapMatrix([(result.values[1] ?? []).slice(0, 2)])).toEqual([[3, 4]]);
      expect(unwrapMatrix([(result.values[2] ?? []).slice(0, 2)])).toEqual([[5, 6]]);
      expect(unwrapMatrix([result.values[3] ?? []])).toEqual([[10, 20, 30]]);
      expect(unwrapMatrix([result.values[4] ?? []])).toEqual([[40, 50, 60]]);
      expect(unwrapMatrix([(result.values[5] ?? []).slice(0, 1)])).toEqual([[100]]);

      expect(result.values[0]?.[2]).toBeInstanceOf(SpreadsheetError);
      expect((result.values[0]?.[2] as SpreadsheetError).type).toBe(ErrorType.NA);
      expect(result.values[1]?.[2]).toBeInstanceOf(SpreadsheetError);
      expect((result.values[1]?.[2] as SpreadsheetError).type).toBe(ErrorType.NA);
      expect(result.values[2]?.[2]).toBeInstanceOf(SpreadsheetError);
      expect((result.values[2]?.[2] as SpreadsheetError).type).toBe(ErrorType.NA);
      expect(result.values[5]?.[1]).toBeInstanceOf(SpreadsheetError);
      expect((result.values[5]?.[1] as SpreadsheetError).type).toBe(ErrorType.NA);
      expect(result.values[5]?.[2]).toBeInstanceOf(SpreadsheetError);
      expect((result.values[5]?.[2] as SpreadsheetError).type).toBe(ErrorType.NA);

      expect(evalFormula("SUM(VSTACK(A1:B2,A3:B3))", cells)).toBe(21);
      expect(evalFormula("ROWS(VSTACK(A1:B3,D1:F2,H1))", cells)).toBe(6);
      expect(evalFormula("COLUMNS(VSTACK(A1:B3,D1:F2,H1))", cells)).toBe(3);
    });

    it("supports TOCOL and TOROW flattening semantics, ignore modes, and downstream scalar consumers", () => {
      const cells = {
        "0,0": 1,
        "0,2": 3,
        "1,0": 4,
        "1,1": new SpreadsheetError(ErrorType.NA),
        "1,2": 6,
      };

      let result = evaluate(parse(tokenize("TOCOL(A1:C2)")), makeContext(cells));
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      expect(result.height).toBe(6);
      expect(result.width).toBe(1);
      expect(result.values.map((row) => unwrapCellValue(row[0] ?? null))).toEqual([
        1,
        0, // blank cells materialize as 0 when not ignored (conformity: batch-5 TOCOL audit)
        3,
        4,
        expect.any(SpreadsheetError),
        6,
      ]);
      expect(result.values[4]?.[0]).toBeInstanceOf(SpreadsheetError);
      expect((result.values[4]?.[0] as SpreadsheetError).type).toBe(ErrorType.NA);

      result = evaluate(parse(tokenize("TOCOL(A1:C2,3,TRUE)")), makeContext(cells));
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      expect(unwrapMatrix(result.values)).toEqual([
        [1],
        [4],
        [3],
        [6],
      ]);

      result = evaluate(parse(tokenize("TOROW(A1:C2,,TRUE)")), makeContext(cells));
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      expect(result.height).toBe(1);
      expect(result.width).toBe(6);
      expect(result.values.map((row) => row.map((cell) => unwrapCellValue(cell ?? null)))).toEqual([
        [1, 4, 0, expect.any(SpreadsheetError), 3, 6], // blank cells materialize as 0 when not ignored
      ]);
      expect(result.values[0]?.[3]).toBeInstanceOf(SpreadsheetError);
      expect((result.values[0]?.[3] as SpreadsheetError).type).toBe(ErrorType.NA);

      expect(evalFormula("SUM(TOROW(A1:C2,3,TRUE))", cells)).toBe(14);
      expect(evalFormula("ROWS(TOCOL(A1:C2,3))", cells)).toBe(4);
      expect(evalFormula("COLUMNS(TOROW(A1:C2,3,TRUE))", cells)).toBe(4);
    });

    it("supports WRAPROWS and WRAPCOLS wrapping, padding, and downstream scalar consumers", () => {
      const cells = {
        "0,0": 1,
        "0,1": 2,
        "0,2": 3,
        "0,3": 4,
        "0,4": 5,
      };

      let result = evaluate(parse(tokenize('WRAPROWS(A1:E1,3,"x")')), makeContext(cells));
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      expect(unwrapMatrix(result.values)).toEqual([
        [1, 2, 3],
        [4, 5, "x"],
      ]);

      result = evaluate(parse(tokenize("WRAPCOLS(A1:E1,2)")), makeContext(cells));
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      expect(unwrapMatrix([(result.values[0] ?? []).slice(0, 3)])).toEqual([[1, 3, 5]]);
      expect(unwrapMatrix([(result.values[1] ?? []).slice(0, 2)])).toEqual([[2, 4]]);
      expect(result.values[1]?.[2]).toBeInstanceOf(SpreadsheetError);
      expect((result.values[1]?.[2] as SpreadsheetError).type).toBe(ErrorType.NA);

      expect(evalFormula("SUM(WRAPROWS(A1:E1,2,0))", cells)).toBe(15);
      expect(evalFormula('SUM(WRAPCOLS(A1:E1,2,""))', cells)).toBe(15);
      expect(evalFormula("ROWS(WRAPROWS(A1:E1,3))", cells)).toBe(2);
      expect(evalFormula("COLUMNS(WRAPCOLS(A1:E1,2))", cells)).toBe(3);
      expect(evalFormula("COLUMNS(WRAPROWS(A1:E1,9))", cells)).toBe(5);
      expect(evalFormula("ROWS(WRAPCOLS(A1:E1,9))", cells)).toBe(5);
    });

    it("supports MAKEARRAY, BYROW, and BYCOL lambda semantics", () => {
      const cells = {
        "0,0": 1,
        "0,1": 2,
        "0,2": 3,
        "1,0": 4,
        "1,1": 5,
        "1,2": 6,
      };

      let result = evaluate(parse(tokenize("MAKEARRAY(2,3,LAMBDA(r,c,r*c))")), makeContext(cells));
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      expect(unwrapMatrix(result.values)).toEqual([
        [1, 2, 3],
        [2, 4, 6],
      ]);

      result = evaluate(parse(tokenize("BYROW(A1:C2,LAMBDA(row,MAX(row)))")), makeContext(cells));
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      expect(unwrapMatrix(result.values)).toEqual([
        [3],
        [6],
      ]);

      result = evaluate(parse(tokenize("BYCOL(A1:C2,LAMBDA(col,SUMSQ(col)))")), makeContext(cells));
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      expect(unwrapMatrix(result.values)).toEqual([[17, 29, 45]]);

      expect(evalFormula("SUM(MAKEARRAY(2,3,LAMBDA(r,c,r*c)))", cells)).toBe(18);
      expect(evalFormula("SUM(BYROW(A1:C2,LAMBDA(row,MAX(row))))", cells)).toBe(9);
      expect(evalFormula("SUM(BYCOL(A1:C2,LAMBDA(col,MAX(col))))", cells)).toBe(15);
    });

    it("supports MAP, REDUCE, and SCAN lambda semantics", () => {
      const cells = {
        "0,0": 1,
        "0,1": 2,
        "0,2": 3,
        "1,0": 4,
        "1,1": 5,
        "1,2": 6,
        "0,3": 10,
        "0,4": 20,
        "0,5": 30,
        "1,3": 40,
        "1,4": 50,
        "1,5": 60,
      };

      let result = evaluate(parse(tokenize("MAP(A1:C2,LAMBDA(a,a*2))")), makeContext(cells));
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      expect(unwrapMatrix(result.values)).toEqual([
        [2, 4, 6],
        [8, 10, 12],
      ]);

      result = evaluate(
        parse(tokenize("MAP(A1:C2,D1:F2,LAMBDA(a,b,a+b))")),
        makeContext(cells),
      );
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      expect(unwrapMatrix(result.values)).toEqual([
        [11, 22, 33],
        [44, 55, 66],
      ]);

      result = evaluate(
        parse(tokenize("SCAN(1,A1:C2,LAMBDA(a,b,a*b))")),
        makeContext(cells),
      );
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      expect(unwrapMatrix(result.values)).toEqual([
        [1, 2, 6],
        [24, 120, 720],
      ]);

      result = evaluate(
        parse(tokenize("SCAN(,A1:C2,LAMBDA(a,b,a+b))")),
        makeContext(cells),
      );
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      expect(unwrapMatrix(result.values)).toEqual([
        [1, 3, 6],
        [10, 15, 21],
      ]);

      expect(evalFormula("SUM(MAP(A1:C2,LAMBDA(a,a^2)))", cells)).toBe(91);
      expect(evalFormula("REDUCE(,A1:C2,LAMBDA(a,b,a+b^2))", cells)).toBe(91);
      expect(evalFormula("REDUCE(10,A1:C2,LAMBDA(a,b,a+b))", cells)).toBe(31);
      expect(evalFormula("SUM(SCAN(0,A1:C2,LAMBDA(a,b,a+b)))", cells)).toBe(56);
      expect(evalFormula("ROWS(SCAN(1,A1:C2,LAMBDA(a,b,a*b)))", cells)).toBe(2);
      expect(evalFormula("COLUMNS(MAP(A1:C2,D1:F2,LAMBDA(a,b,a+b)))", cells)).toBe(3);
    });

    it("returns spreadsheet errors for invalid SEQUENCE dimensions and TRANSPOSE/HSTACK/VSTACK/MAP/REDUCE/SCAN arity", () => {
      let result = evalFormula("SEQUENCE()", {});
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);

      result = evalFormula("SEQUENCE(0)", {});
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);

      result = evalFormula("SEQUENCE(2,-1)", {});
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);

      result = evalFormula("TRANSPOSE()", {});
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);

      result = evalFormula("HSTACK()", {});
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);

      result = evalFormula("VSTACK()", {});
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);

      result = evalFormula("TOCOL()", {});
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);

      result = evalFormula("TOROW()", {});
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);

      result = evalFormula("TOCOL(A1:B2,4)", { "0,0": 1 });
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);

      result = evalFormula("TOROW(A1:B2,3)", {
        "0,1": new SpreadsheetError(ErrorType.NA),
      });
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.CALC);

      result = evalFormula("WRAPROWS()", {});
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);

      result = evalFormula("WRAPCOLS()", {});
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);

      result = evalFormula("MAKEARRAY()", {});
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);

      result = evalFormula("BYROW()", {});
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);

      result = evalFormula("BYCOL()", {});
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);

      result = evalFormula("MAP()", {});
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);

      result = evalFormula("REDUCE()", {});
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);

      result = evalFormula("SCAN()", {});
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);

      result = evalFormula("LAMBDA(x,x+1)", {});
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.CALC);

      expect(evalFormula("LAMBDA(x,x+1)(1)", {})).toBe(2);
    });

    it("returns spreadsheet errors for invalid shaping coordinates", () => {
      const cells = {
        "0,0": 1,
        "0,1": 2,
        "1,0": 3,
        "1,1": 4,
      };

      let result = evalFormula("TAKE(A1:B2,0)", cells);
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.CALC);

      result = evalFormula("DROP(A1:B2,2)", cells);
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.CALC);

      result = evalFormula("CHOOSECOLS(A1:B2,0)", cells);
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);

      result = evalFormula("CHOOSEROWS(A1:B2,3)", cells);
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);

      result = evalFormula("WRAPROWS(A1:B2,2)", cells);
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);

      result = evalFormula("WRAPCOLS(A1:B1,0)", { "0,0": 1, "0,1": 2 });
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.NUM);

      result = evalFormula("MAKEARRAY(0,2,LAMBDA(r,c,1))", cells);
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);

      result = evalFormula("MAKEARRAY(2,2,1)", cells);
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);

      result = evalFormula("BYROW(A1:B2,1)", cells);
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.CALC);

      result = evalFormula("BYCOL(A1:B2,LAMBDA(x,y,1))", cells);
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);

      result = evalFormula("BYROW(A1:B2,LAMBDA(x,x))", cells);
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.CALC);
    });

    it("returns spreadsheet errors for invalid MAP, REDUCE, and SCAN lambda semantics", () => {
      const cells = {
        "0,0": 1,
        "0,1": 2,
        "1,0": 3,
        "1,1": 4,
        "0,2": 10,
        "1,2": 20,
      };

      let result = evalFormula("MAP(A1:B2,C1:C2,LAMBDA(a,b,a+b))", cells);
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);

      result = evalFormula("MAP(A1:B2,LAMBDA(a,A1:B2))", cells);
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.CALC);

      result = evalFormula("REDUCE(0,A1:B2,1)", cells);
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);

      result = evalFormula("REDUCE(0,A1:B2,LAMBDA(a,a))", cells);
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);

      result = evalFormula("SCAN(0,A1:B2,1)", cells);
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);

      result = evalFormula("SCAN(0,A1:B2,LAMBDA(a,b,A1:B2))", cells);
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.CALC);
    });

    it("supports SORT and SORTBY array ordering semantics", () => {
      const cells = {
        "0,0": 2,
        "0,1": "b",
        "1,0": 1,
        "1,1": "c",
        "2,0": 2,
        "2,1": "a",
        "4,0": 9,
        "4,1": 7,
        "4,2": 8,
        "5,0": "c",
        "5,1": "a",
        "5,2": "b",
      };

      let result = evaluate(parse(tokenize("SORT(A1:B3)")), makeContext(cells));
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      expect(result.values.map((row) => row.map((cell) => unwrapCellValue(cell ?? null)))).toEqual([
        [1, "c"],
        [2, "b"],
        [2, "a"],
      ]);

      expect(evalFormula("SUM(SORT(A1:B3,2,-1))", cells)).toBe(5);

      result = evaluate(parse(tokenize("SORT(A1:B3,2,-1)")), makeContext(cells));
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      expect(result.values.map((row) => row.map((cell) => unwrapCellValue(cell ?? null)))).toEqual([
        [1, "c"],
        [2, "b"],
        [2, "a"],
      ]);

      result = evaluate(parse(tokenize("SORT(A5:C6,2,1,TRUE)")), makeContext(cells));
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      expect(result.values.map((row) => row.map((cell) => unwrapCellValue(cell ?? null)))).toEqual([
        [7, 8, 9],
        ["a", "b", "c"],
      ]);

      result = evaluate(parse(tokenize("SORTBY(A1:B3,B1:B3,1,A1:A3,-1)")), makeContext(cells));
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      expect(result.values.map((row) => row.map((cell) => unwrapCellValue(cell ?? null)))).toEqual([
        [2, "a"],
        [2, "b"],
        [1, "c"],
      ]);
    });

    it("supports UNIQUE row and column dedupe semantics", () => {
      const cells = {
        "0,0": 1,
        "0,1": "red",
        "1,0": 2,
        "1,1": "blue",
        "2,0": 1,
        "2,1": "red",
        "3,0": 3,
        "3,1": "blue",
        "5,0": "x",
        "5,1": "x",
        "5,2": "y",
        "6,0": 1,
        "6,1": 1,
        "6,2": 2,
      };

      let result = evaluate(parse(tokenize("UNIQUE(A1:B4)")), makeContext(cells));
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      expect(result.values.map((row) => row.map((cell) => unwrapCellValue(cell ?? null)))).toEqual([
        [1, "red"],
        [2, "blue"],
        [3, "blue"],
      ]);

      result = evaluate(parse(tokenize("UNIQUE(A1:B4,FALSE,TRUE)")), makeContext(cells));
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      expect(result.values.map((row) => row.map((cell) => unwrapCellValue(cell ?? null)))).toEqual([
        [2, "blue"],
        [3, "blue"],
      ]);

      result = evaluate(parse(tokenize("UNIQUE(A6:C7,TRUE)")), makeContext(cells));
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      expect(result.values.map((row) => row.map((cell) => unwrapCellValue(cell ?? null)))).toEqual([
        ["x", "y"],
        [1, 2],
      ]);
      expect(evalFormula("COLUMNS(UNIQUE(A6:C7,TRUE,TRUE))", cells)).toBe(1);
    });

    it("projects FILTER, SORT, SORTBY, and UNIQUE across selected columns", () => {
      const cells = {
        "0,0": 10,
        "0,1": 20,
        "0,2": 30,
        "0,3": 40,
        "1,0": "a",
        "1,1": "b",
        "1,2": "c",
        "1,3": "d",
        "2,0": true,
        "2,1": false,
        "2,2": true,
        "2,3": false,
        "4,0": 3,
        "4,1": 1,
        "4,2": 2,
        "4,3": 4,
        "5,0": "c",
        "5,1": "a",
        "5,2": "b",
        "5,3": "d",
        "7,0": 9,
        "7,1": 7,
        "7,2": 8,
        "7,3": 6,
        "8,0": "w",
        "8,1": "x",
        "8,2": "y",
        "8,3": "z",
        "10,0": 2,
        "10,1": 4,
        "10,2": 1,
        "10,3": 3,
        "12,0": "x",
        "12,1": "x",
        "12,2": "y",
        "12,3": "z",
        "13,0": 1,
        "13,1": 1,
        "13,2": 2,
        "13,3": 3,
      };

      let result = evaluate(parse(tokenize("FILTER(A1:D2,A3:D3)")), makeContext(cells));
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      expect(unwrapMatrix(result.values)).toEqual([
        [10, 30],
        ["a", "c"],
      ]);

      result = evaluate(parse(tokenize("SORT(A5:D6,2,1,TRUE)")), makeContext(cells));
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      expect(unwrapMatrix(result.values)).toEqual([
        [1, 2, 3, 4],
        ["a", "b", "c", "d"],
      ]);

      result = evaluate(parse(tokenize("SORTBY(A8:D9,A11:D11,-1)")), makeContext(cells));
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      expect(unwrapMatrix(result.values)).toEqual([
        [7, 6, 9, 8],
        ["x", "z", "w", "y"],
      ]);

      result = evaluate(parse(tokenize("UNIQUE(A13:D14,TRUE)")), makeContext(cells));
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      expect(unwrapMatrix(result.values)).toEqual([
        ["x", "y", "z"],
        [1, 2, 3],
      ]);
    });

    it("returns spreadsheet errors for invalid SORT, SORTBY, and UNIQUE inputs", () => {
      const cells = {
        "0,0": 1,
        "0,1": 2,
        "1,0": 1,
        "1,1": 2,
        "0,2": 10,
      };

      let result = evalFormula("SORT(A1:B2,3)", cells);
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);

      result = evalFormula("SORT(A1:B2,1,0)", cells);
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);

      result = evalFormula("SORTBY(A1:B2,C1:C1)", cells);
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);

      result = evalFormula("UNIQUE(A1:B2,FALSE,TRUE)", cells);
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.CALC);
    });

    it("supports FILTER include masks and downstream scalar consumers", () => {
      const cells = {
        "0,0": "x",
        "0,1": 10,
        "1,0": "y",
        "1,1": 20,
        "2,0": "x",
        "2,1": 30,
        "3,0": "x",
        "3,1": 40,
      };

      const result = evaluate(parse(tokenize('FILTER(B1:B4,A1:A4="x")')), makeContext(cells));
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      expect(unwrapMatrix(result.values)).toEqual([
        [10],
        [30],
        [40],
      ]);

      expect(evalFormula('SUM(TAKE(FILTER(B1:B4,A1:A4="x"),2))', cells)).toBe(40);
    });

    it("returns spreadsheet errors or if_empty values for empty FILTER results", () => {
      const cells = {
        "0,0": "x",
        "0,1": 10,
        "1,0": "y",
        "1,1": 20,
      };

      let result = evalFormula('FILTER(B1:B2,A1:A2="z")', cells);
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.CALC);

      result = evalFormula('FILTER(B1:B2,A1:A2="z","none")', cells);
      expect(result).toBe("none");
    });

    it("returns spreadsheet errors for invalid FILTER masks", () => {
      const cells = {
        "0,0": 1,
        "0,1": 10,
        "1,0": 2,
        "1,1": 20,
        "2,0": 3,
        "2,1": 30,
      };

      const result = evalFormula("FILTER(A1:B3,A1:A2>0)", cells);
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);
    });

    it("supports localized lookup aliases and wildcard exact matching", () => {
      const cells = {
        "0,0": "apples",
        "1,0": "bananas",
        "2,0": "berries",
        "0,1": 10,
        "1,1": 20,
        "2,1": 30,
      };

      expect(evalFormula('EQUIV("b*"; A1:A3; 0)', cells, { decimalSeparator: "," })).toBe(2);
      expect(evalFormula('RECHERCHEV("b*"; A1:B3; 2; FAUX)', cells, { decimalSeparator: "," })).toBe(20);
      expect(evalFormula('EQUIVX("b*"; A1:A3; 2)', cells, { decimalSeparator: "," })).toBe(2);
      expect(evalFormula('RECHERCHEX("b*"; A1:A3; B1:B3; "raté"; 2)', cells, { decimalSeparator: "," })).toBe(20);
      expect(evalFormula('LIGNE()', cells, { decimalSeparator: "," }, { currentCell: { row: 6, col: 1 } })).toBe(7);
    });

    it("supports reverse search and not-found branches for xlookup helpers", () => {
      const cells = {
        "0,0": "apples",
        "1,0": "bananas",
        "2,0": "bananas",
        "3,0": "carrots",
        "0,1": 10,
        "1,1": 20,
        "2,1": 25,
        "3,1": 30,
      };

      expect(evalFormula('XMATCH("bananas", A1:A4, 0, -1)', cells)).toBe(3);
      expect(evalFormula('XLOOKUP("bananas", A1:A4, B1:B4, "missing", 0, -1)', cells)).toBe(25);
      expect(evalFormula('XLOOKUP("pears", A1:A4, B1:B4, "missing")', cells)).toBe("missing");
    });

    it("uses binary search direction for search_mode=2/-2 exact and approximate matches", () => {
      // search_mode=-2 must scan from the right for exact matches; a naive
      // forward-only scan would return the FIRST occurrence instead of the last.
      // Grid: {10,20,30,30,50} as a row vector A1:E1.
      const dupCells = {
        "0,0": 10, "0,1": 20, "0,2": 30, "0,3": 30, "0,4": 50,
      };
      // search_mode=2  → scan forward → first 30 at position 3
      expect(evalFormula("XMATCH(30, A1:E1, 0, 2)", dupCells)).toBe(3);
      // search_mode=-2 → scan backward → last  30 at position 4
      // This FAILS under a naive forward-only implementation.
      expect(evalFormula("XMATCH(30, A1:E1, 0, -2)", dupCells)).toBe(4);

      // Approximate match (match_mode=-1) via binary search on ascending sorted data.
      // search_mode=2: nearest below 35 in {10,20,30,40,50} is 30 at position 3.
      const sortedCells = {
        "0,0": 10, "0,1": 20, "0,2": 30, "0,3": 40, "0,4": 50,
      };
      expect(evalFormula("XMATCH(35, A1:E1, -1, 2)", sortedCells)).toBe(3);
      expect(evalFormula("XMATCH(25, A1:E1, 1, 2)", sortedCells)).toBe(3);  // nearest above 25 → 30 at pos 3
    });

    it("returns row and column array results for spill-aware xlookup matches", () => {
      const cells = {
        "0,0": "apples",
        "1,0": "bananas",
        "2,0": "carrots",
        "0,1": 10,
        "0,2": 100,
        "1,1": 20,
        "1,2": 200,
        "2,1": 30,
        "2,2": 300,
        "4,0": "Q1",
        "4,1": "Q2",
        "4,2": "Q3",
        "5,0": 1000,
        "5,1": 1250,
        "5,2": 1500,
        "6,0": 10,
        "6,1": 12.5,
        "6,2": 15,
      };

      let result = evaluate(parse(tokenize('XLOOKUP("bananas", A1:A3, B1:C3)')), makeContext(cells));
      expect(isReferenceValue(result)).toBe(true);
      if (!isReferenceValue(result)) {
        throw new Error("Expected a reference result");
      }
      expect(result.height).toBe(1);
      expect(result.width).toBe(2);
      expect(result.values.map((row) => row.map((cell) => unwrapCellValue(cell ?? null)))).toEqual([
        [20, 200],
      ]);

      result = evaluate(parse(tokenize('XLOOKUP("Q2", A5:C5, A6:C7)')), makeContext(cells));
      expect(isReferenceValue(result)).toBe(true);
      if (!isReferenceValue(result)) {
        throw new Error("Expected a reference result");
      }
      expect(result.height).toBe(2);
      expect(result.width).toBe(1);
      expect(result.values.map((row) => row.map((cell) => unwrapCellValue(cell ?? null)))).toEqual([
        [1250],
        [12.5],
      ]);

      result = evaluate(
        parse(tokenize('XLOOKUP("bananas", A1:A3, CHOOSECOLS(B1:D3,3,1))')),
        makeContext({
          ...cells,
          "0,3": 1000,
          "1,3": 2000,
          "2,3": 3000,
        }),
      );
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      expect(unwrapMatrix(result.values)).toEqual([[2000, 20]]);
    });

    it("returns spreadsheet errors for invalid lookup coordinates and misses", () => {
      const cells = {
        "0,0": "apples",
        "1,0": "bananas",
        "0,1": 10,
        "1,1": 20,
      };

      let result = evalFormula("INDEX(A1:B2, 3, 1)", cells);
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.REF);

      result = evalFormula('MATCH("pears", A1:A2, 0)', cells);
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.NA);

      result = evalFormula('VLOOKUP("apples", A1:B2, 3, FALSE)', cells);
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.REF);

      result = evalFormula('XMATCH("apples", A1:A2, 0, 0)', cells);
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);

      result = evalFormula('XLOOKUP("apples", A1:A2, B1:C1)', cells);
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.VALUE);

      result = evalFormula("SUM(INDEX(A1:B2, 0, 3))", cells);
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.REF);
    });

    it("returns #NAME? for unknown functions", () => {
      const result = evalFormula("UNKNOWN(1)");
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.NAME);
    });
  });

  describe("error propagation", () => {
    it("propagates errors through arithmetic", () => {
      const cells = { "0,0": new SpreadsheetError(ErrorType.REF) };
      const result = evalFormula("A1 + 1", cells);
      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.REF);
    });
  });

  describe("type coercion", () => {
    it("coerces string to number in arithmetic", () => {
      const cells = { "0,0": "5" };
      expect(evalFormula("A1 + 3", cells)).toBe(8);
    });

    it("returns #VALUE! for non-numeric string in arithmetic", () => {
      const cells = { "0,0": "hello" };
      const result = evalFormula("A1 + 1", cells);
      expect(result).toBeInstanceOf(SpreadsheetError);
    });
  });
});
