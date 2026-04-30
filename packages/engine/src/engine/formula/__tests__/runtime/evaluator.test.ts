import { describe, it, expect } from "vitest";
import type { FormulaDialectOptions } from "../../dialect";
import { tokenize } from "../../tokenizer";
import { parse } from "../../parser";
import { evaluate, EvalContext } from "../../evaluator";
import type { CellValue } from "@msheet/core/types";
import { SpreadsheetError, ErrorType } from "@msheet/core/errors";
import { numberBackend } from "@msheet/core/numeric";
import { unwrapCellValue } from "../../../../test-utils/cell-values";
import type { DateOrderPreference } from "@msheet/core/temporal";
import { isArrayValue } from "../../reference-value";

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


describe("evaluator", () => {
  describe("array expressions", () => {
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

    it("lets XLOOKUP consume computed array return arrays", () => {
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
        "0,3": 1000,
        "1,3": 2000,
        "2,3": 3000,
      };

      const result = evaluate(
        parse(tokenize('XLOOKUP("bananas", A1:A3, CHOOSECOLS(B1:D3,3,1))')),
        makeContext(cells),
      );
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      expect(unwrapMatrix(result.values)).toEqual([[2000, 20]]);
    });

  });
});
