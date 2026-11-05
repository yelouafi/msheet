import {captureEvaluationClock} from "@msheet/core/temporal";
import {resolveValueConversion} from "../../coercion";
import { describe, expect, it } from "vitest";
import type { CellValue } from "@msheet/core/types";
import { ErrorType, SpreadsheetError } from "@msheet/core/errors";
import { numberBackend } from "@msheet/core/numeric";
import type { DateOrderPreference } from "@msheet/core/temporal";
import type { FormulaDialectOptions } from "../../dialect";
import type { EvalContext } from "../../eval-context";
import { evaluate } from "../../evaluator";
import { parse } from "../../parser";
import { isArrayValue, isReferenceValue } from "../../reference-value";
import { tokenize } from "../../tokenizer";
import { unwrapCellValue } from "../helpers/cell-values";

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
  return {conversion: resolveValueConversion({locale: options.locale ?? "en-US",dateOrderPreference: options.dateOrderPreference ?? "browser",decimalSeparator: options.decimalSeparator,thousandsSeparator: options.thousandsSeparator}, numberBackend),
    currentSheet: "Sheet1",
    currentCell: options.currentCell ?? { row: 0, col: 0 },
    numeric: numberBackend,
    clock: captureEvaluationClock(options.now ?? new Date("2026-11-05T12:00:00Z")),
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
  });

  describe("cell references", () => {
    it("reads cell values", () => {
      expect(evalFormula("A1 + B1", { "0,0": 10, "0,1": 20 })).toBe(30);
    });

    it("treats empty cells as null (0 in arithmetic)", () => {
      expect(evalFormula("A1 + 1")).toBe(1);
    });
  });

  describe("function calls", () => {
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

it("distinguishes blank defined names from missing names", () => {
  const context = makeContext();
  context.resolveDefinedName = name => name === "BLANK" ? null : undefined;
  expect(evaluate(parse(tokenize("Blank")), context)).toBeNull();
  expect(evaluate(parse(tokenize("Missing")), context)).toBeInstanceOf(SpreadsheetError);
  expect(evaluate(parse(tokenize("Missing")), context)).toMatchObject({type: ErrorType.NAME});
  context.names = {BLANK: null};
  context.resolveDefinedName = () => numberBackend.fromNumber(99);
  expect(evaluate(parse(tokenize("Blank")), context)).toBeNull();
});
