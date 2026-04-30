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

    it("returns #VALUE! for mismatched lifted statistical helper shapes", () => {
      const cells = {
        "0,0": 1,
        "1,0": 2,
        "2,0": 3,
        "0,1": 1,
        "1,1": 2,
      };

      const result = evaluate(parse(tokenize("STANDARDIZE(A1:A3,B1:B2,1)")), makeContext(cells));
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

  describe("functions", () => {
    it("keeps commas as argument separators in comma-separated calls", () => {
      expect(evalFormula("SUM(1,2)")).toBe(3);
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

  });
});
