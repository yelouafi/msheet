import { describe, it, expect } from "vitest";
import { tokenize } from "../../tokenizer";
import { parse } from "../../parser";
import { evaluate, type EvalContext } from "../../evaluator";
import type { CellValue } from "@msheet/core/types";
import { SpreadsheetError, ErrorType } from "@msheet/core/errors";
import { numberBackend } from "@msheet/core/numeric";
import { unwrapCellValue } from "../../../../test-utils/cell-values";
import { isArrayValue } from "../../reference-value";

function toCellValue(value: CellValue | number): CellValue {
  return typeof value === "number" ? numberBackend.fromNumber(value) : value;
}

function makeContext(cells: Record<string, CellValue | number> = {}): EvalContext {
  return {
    currentSheet: "Sheet1",
    currentCell: { row: 0, col: 0 },
    numeric: numberBackend,
    getCellValue(_sheet: string, row: number, col: number): CellValue {
      const key = `${row},${col}`;
      return key in cells ? toCellValue(cells[key]) : null;
    },
    getCellInput(): string | null {
      return null;
    },
    isRowFiltered(): boolean {
      return false;
    },
    isRowManuallyHidden(): boolean {
      return false;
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

function unwrapMatrix(values: CellValue[][]) {
  return values.map((row) => row.map((cell) => unwrapCellValue(cell ?? null)));
}

describe("evaluator", () => {
  describe("array integration", () => {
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

    it("lets array lambdas call functions from other packs", () => {
      const cells = {
        "0,0": 1,
        "0,1": 2,
        "0,2": 3,
        "1,0": 4,
        "1,1": 5,
        "1,2": 6,
      };

      const result = evaluate(
        parse(tokenize("BYCOL(A1:C2,LAMBDA(col,SUMSQ(col)))")),
        makeContext(cells),
      );
      expect(isArrayValue(result)).toBe(true);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      expect(unwrapMatrix(result.values)).toEqual([[17, 29, 45]]);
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
