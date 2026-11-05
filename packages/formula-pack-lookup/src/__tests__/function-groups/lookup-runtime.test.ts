import {captureEvaluationClock} from "@msheet/core/temporal";
import {resolveValueConversion} from "@msheet/formula/coercion";
import { describe, expect, it } from "vitest";
import { numberBackend, isNumericValue, numericToApproxNumber } from "@msheet/core/numeric";
import type { CellValue } from "@msheet/core/types";
import type { EvalContext } from "@msheet/formula/eval-context";
import { evaluate } from "@msheet/formula/evaluator";
import { createFormulaFunctionRegistry } from "@msheet/formula/function-registry";
import { parse } from "@msheet/formula/parser";
import {
  isReferenceValue,
  materializeFormulaResult,
  type FormulaResult,
} from "@msheet/formula/reference-value";
import { tokenize } from "@msheet/formula/test-utils/conformity";
import { FORMULA_FUNCTION_PACK } from "../../index";
import { ErrorType, err, matrix, runAuditCase, type AuditFormulaCase } from "../harness";

type NamedAuditCase = [description: string, spec: AuditFormulaCase];
type InputScalar = CellValue | number;

const registry = createFormulaFunctionRegistry([FORMULA_FUNCTION_PACK]);

function runCases(cases: NamedAuditCase[]) {
  cases.forEach(([description, spec]) => {
    it(description, () => runAuditCase(spec));
  });
}

function toCellValue(value: InputScalar): CellValue {
  return typeof value === "number" ? numberBackend.fromNumber(value) : value;
}

function makeContext(cells: Record<string, InputScalar> = {}): EvalContext {
  return {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend),
    currentSheet: "Sheet1",
    currentCell: { row: 0, col: 0 },
    functionRegistry: registry,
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
    getRangeValues(
      _sheet: string,
      startRow: number,
      startCol: number,
      endRow: number,
      endCol: number,
    ): CellValue[][] {
      const result: CellValue[][] = [];
      for (let row = startRow; row <= endRow; row++) {
        const outputRow: CellValue[] = [];
        for (let col = startCol; col <= endCol; col++) {
          const key = `${row},${col}`;
          outputRow.push(key in cells ? toCellValue(cells[key]) : null);
        }
        result.push(outputRow);
      }
      return result;
    },
  };
}

function evaluateLookupFormula(input: string, cells: Record<string, InputScalar>) {
  const ast = parse(tokenize(input), { functionRegistry: registry });
  return evaluate(ast, makeContext(cells));
}

function unwrapValue(value: CellValue | FormulaResult): string | number | boolean | null | object {
  const materialized = materializeFormulaResult(value);
  if (isNumericValue(materialized)) return numericToApproxNumber(materialized);
  return materialized;
}

function unwrapMatrix(values: CellValue[][]) {
  return values.map((row) => row.map((cell) => unwrapValue(cell ?? null)));
}

const lookupCells = {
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

const liftedLookupCells = {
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
};

describe("runtime ownership: lookup pack", () => {
  describe("range lookup helpers", () => {
    runCases([
      ["matches exact values in vertical ranges", {
        formula: '=MATCH("bananas", A2:A4, 0)',
        cells: lookupCells,
        expected: 2,
      }],
      ["matches approximate values with MATCH semantics", {
        formula: "=MATCH(6, A6:D6, 1)",
        cells: lookupCells,
        expected: 3,
      }],
      ["returns exact vertical lookup values", {
        formula: '=VLOOKUP("carrots", A2:B4, 2, FALSE)',
        cells: lookupCells,
        expected: 30,
      }],
      ["returns exact horizontal lookup values", {
        formula: '=HLOOKUP("Q2", A8:C9, 2, FALSE)',
        cells: lookupCells,
        expected: 125,
      }],
      ["matches exact values with XMATCH defaults", {
        formula: '=XMATCH("bananas", A2:A4)',
        cells: lookupCells,
        expected: 2,
      }],
      ["returns exact values with XLOOKUP defaults", {
        formula: '=XLOOKUP("carrots", A2:A4, B2:B4)',
        cells: lookupCells,
        expected: 30,
      }],
      ["uses next-larger XMATCH approximate mode", {
        formula: "=XMATCH(6, A6:D6, 1)",
        cells: lookupCells,
        expected: 4,
      }],
      ["uses next-smaller XLOOKUP approximate mode", {
        formula: '=XLOOKUP(6, A6:D6, A9:D9, "missing", -1)',
        cells: lookupCells,
        expected: 150,
      }],
    ]);
  });

  describe("lifted lookup selectors", () => {
    runCases([
      ["lifts MATCH lookup values and match modes", {
        formula: "=MATCH(A1:A3,D1:D5,B1:B3)",
        cells: liftedLookupCells,
        expected: matrix([[1], [2], [3]]),
      }],
      ["lifts XMATCH lookup values, match modes, and search modes", {
        formula: "=XMATCH(A5:A6,E5:E8,B5:B6,C5:C6)",
        cells: liftedLookupCells,
        expected: matrix([[2], [3]]),
      }],
      ["lifts XMATCH defaults across lookup values", {
        formula: "=XMATCH(A1:A2,D1:D4)",
        cells: {
          "0,0": "bananas",
          "1,0": "carrots",
          "0,3": "apples",
          "1,3": "bananas",
          "2,3": "bananas",
          "3,3": "carrots",
        },
        expected: matrix([[2], [4]]),
      }],
      ["lifts VLOOKUP selector arguments only", {
        formula: "=VLOOKUP(A8:A10,E10:F14,B8:B10,C8:C10)",
        cells: liftedLookupCells,
        expected: matrix([[100], [300], [40]]),
      }],
      ["lifts HLOOKUP selector arguments only", {
        formula: "=HLOOKUP(A12:A14,F7:J8,B12:B14,C12:C14)",
        cells: liftedLookupCells,
        expected: matrix([[100], [300], [40]]),
      }],
      ["lifts VLOOKUP default range lookup arguments", {
        formula: "=VLOOKUP(A8:A10,E10:F14,B8:B10)",
        cells: liftedLookupCells,
        expected: matrix([[100], [300], [40]]),
      }],
      ["lifts HLOOKUP default range lookup arguments", {
        formula: "=HLOOKUP(A12:A14,F7:J8,B12:B14)",
        cells: liftedLookupCells,
        expected: matrix([[100], [300], [40]]),
      }],
    ]);
  });

  describe("localized aliases and search modes", () => {
    const cells = {
      "0,0": "apples",
      "1,0": "bananas",
      "2,0": "berries",
      "0,1": 10,
      "1,1": 20,
      "2,1": 30,
    };

    runCases([
      ["supports localized MATCH wildcard exact aliases", {
        formula: '=EQUIV("b*"; A1:A3; 0)',
        cells,
        dialect: { decimalSeparator: "," },
        expected: 2,
      }],
      ["supports localized VLOOKUP wildcard exact aliases", {
        formula: '=RECHERCHEV("b*"; A1:B3; 2; FAUX)',
        cells,
        dialect: { decimalSeparator: "," },
        expected: 20,
      }],
      ["supports localized XMATCH wildcard aliases", {
        formula: '=EQUIVX("b*"; A1:A3; 2)',
        cells,
        dialect: { decimalSeparator: "," },
        expected: 2,
      }],
      ["supports localized XLOOKUP wildcard aliases", {
        formula: '=RECHERCHEX("b*"; A1:A3; B1:B3; "raté"; 2)',
        cells,
        dialect: { decimalSeparator: "," },
        expected: 20,
      }],
    ]);
  });

  describe("xlookup search modes", () => {
    runCases([
      ["supports reverse XMATCH search", {
        formula: '=XMATCH("bananas", A1:A4, 0, -1)',
        cells: {
          "0,0": "apples",
          "1,0": "bananas",
          "2,0": "bananas",
          "3,0": "carrots",
        },
        expected: 3,
      }],
      ["supports reverse XLOOKUP search", {
        formula: '=XLOOKUP("bananas", A1:A4, B1:B4, "missing", 0, -1)',
        cells: {
          "0,0": "apples",
          "1,0": "bananas",
          "2,0": "bananas",
          "3,0": "carrots",
          "0,1": 10,
          "1,1": 20,
          "2,1": 25,
          "3,1": 30,
        },
        expected: 25,
      }],
      ["returns XLOOKUP if-not-found branches", {
        formula: '=XLOOKUP("pears", A1:A4, B1:B4, "missing")',
        cells: {
          "0,0": "apples",
          "1,0": "bananas",
          "2,0": "bananas",
          "3,0": "carrots",
          "0,1": 10,
          "1,1": 20,
          "2,1": 25,
          "3,1": 30,
        },
        expected: "missing",
      }],
      ["scans forward for binary exact matches", {
        formula: "=XMATCH(30, A1:E1, 0, 2)",
        cells: { "0,0": 10, "0,1": 20, "0,2": 30, "0,3": 30, "0,4": 50 },
        expected: 3,
      }],
      ["scans backward for reverse binary exact matches", {
        formula: "=XMATCH(30, A1:E1, 0, -2)",
        cells: { "0,0": 10, "0,1": 20, "0,2": 30, "0,3": 30, "0,4": 50 },
        expected: 4,
      }],
      ["uses next-smaller binary approximate matches", {
        formula: "=XMATCH(35, A1:E1, -1, 2)",
        cells: { "0,0": 10, "0,1": 20, "0,2": 30, "0,3": 40, "0,4": 50 },
        expected: 3,
      }],
      ["uses next-larger binary approximate matches", {
        formula: "=XMATCH(25, A1:E1, 1, 2)",
        cells: { "0,0": 10, "0,1": 20, "0,2": 30, "0,3": 40, "0,4": 50 },
        expected: 3,
      }],
    ]);
  });

  describe("error handling", () => {
    const cells = {
      "0,0": "apples",
      "1,0": "bananas",
      "0,1": 10,
      "1,1": 20,
    };

    runCases([
      ["returns #N/A for missed exact MATCH", {
        formula: '=MATCH("pears", A1:A2, 0)',
        cells,
        expected: err(ErrorType.NA),
      }],
      ["returns #REF! for out-of-bounds VLOOKUP columns", {
        formula: '=VLOOKUP("apples", A1:B2, 3, FALSE)',
        cells,
        expected: err(ErrorType.REF),
      }],
      ["returns #VALUE! for invalid XMATCH search mode", {
        formula: '=XMATCH("apples", A1:A2, 0, 0)',
        cells,
        expected: err(ErrorType.VALUE),
      }],
      ["returns #VALUE! for mismatched XLOOKUP result shapes", {
        formula: '=XLOOKUP("apples", A1:A2, B1:C1)',
        cells,
        expected: err(ErrorType.VALUE),
      }],
    ]);
  });

  describe("reference-returning XLOOKUP", () => {
    it("returns row and column reference slices for range return arrays", () => {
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

      let result = evaluateLookupFormula('XLOOKUP("bananas", A1:A3, B1:C3)', cells);
      expect(isReferenceValue(result)).toBe(true);
      if (!isReferenceValue(result)) {
        throw new Error("Expected a reference result");
      }
      expect(result.height).toBe(1);
      expect(result.width).toBe(2);
      expect(unwrapMatrix(result.values)).toEqual([[20, 200]]);

      result = evaluateLookupFormula('XLOOKUP("Q2", A5:C5, A6:C7)', cells);
      expect(isReferenceValue(result)).toBe(true);
      if (!isReferenceValue(result)) {
        throw new Error("Expected a reference result");
      }
      expect(result.height).toBe(2);
      expect(result.width).toBe(1);
      expect(unwrapMatrix(result.values)).toEqual([[1250], [12.5]]);
    });
  });
});
