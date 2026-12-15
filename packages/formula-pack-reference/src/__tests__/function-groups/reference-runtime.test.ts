import {captureEvaluationClock} from "@msheet/core/temporal";
import {resolveValueConversion} from "@msheet/formula/coercion";
import { describe, expect, it } from "vitest";
import { isNumericValue, numberBackend, numericToApproxNumber } from "@msheet/core/numeric";
import type { CellValue } from "@msheet/core/types";
import type { EvalContext } from "@msheet/formula/eval-context";
import { evaluate } from "@msheet/formula/evaluator";
import { createFormulaFunctionRegistry } from "@msheet/formula/function-registry";
import { parse } from "@msheet/formula/parser";
import {
  isArrayValue,
  isReferenceValue,
  materializeFormulaResult,
  type FormulaResult,
} from "@msheet/formula/reference-value";
import { tokenize } from "@msheet/formula/test-utils/conformity";
import { FORMULA_FUNCTION_PACK as ARRAY_FORMULA_FUNCTION_PACK } from "@msheet/formula-pack-array";
import { FORMULA_FUNCTION_PACK } from "../../index";
import { ErrorType, err, matrix, runAuditCase, type AuditFormulaCase } from "../harness";

type NamedAuditCase = [description: string, spec: AuditFormulaCase];
type InputScalar = CellValue | number;

const referenceRegistry = createFormulaFunctionRegistry([FORMULA_FUNCTION_PACK]);
const referenceArrayRegistry = createFormulaFunctionRegistry([
  FORMULA_FUNCTION_PACK,
  ARRAY_FORMULA_FUNCTION_PACK,
]);

function runCases(cases: NamedAuditCase[]) {
  cases.forEach(([description, spec]) => {
    it(description, () => runAuditCase(spec));
  });
}

function toCellValue(value: InputScalar): CellValue {
  return typeof value === "number" ? numberBackend.fromNumber(value) : value;
}

function makeContext(
  cells: Record<string, InputScalar> = {},
  registry = referenceRegistry,
): EvalContext {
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

function evaluateReferenceFormula(
  input: string,
  cells: Record<string, InputScalar>,
  registry = referenceRegistry,
) {
  const ast = parse(tokenize(input), { functionRegistry: registry });
  return evaluate(ast, makeContext(cells, registry));
}

function unwrapValue(value: CellValue | FormulaResult): string | number | boolean | null | object {
  const materialized = materializeFormulaResult(value);
  if (isNumericValue(materialized)) return numericToApproxNumber(materialized);
  return materialized;
}

function unwrapMatrix(values: CellValue[][]) {
  return values.map((row) => row.map((cell) => unwrapValue(cell ?? null)));
}

describe("AREAS multi-area references", () => {
  it("counts parenthesized nonadjacent reference areas", () => {
    expect(unwrapValue(evaluateReferenceFormula(
      "AREAS((A1:B2,D1:D3))",
      referenceCells,
    ))).toBe(2);
  });
});

const referenceCells = {
  "0,0": "Key",
  "0,1": "Value",
  "1,0": "apples",
  "1,1": 10,
  "2,0": "bananas",
  "2,1": 20,
  "3,0": "carrots",
  "3,1": 30,
};

const liftedAddressCells = {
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

describe("runtime ownership: reference pack", () => {
  describe("range reference helpers", () => {
    runCases([
      ["chooses scalar arguments", {
        formula: "=CHOOSE(2, 10, 20, 30)",
        cells: referenceCells,
        expected: 20,
      }],
      ["returns the current row number", {
        formula: "=ROW()",
        cells: referenceCells,
        context: { currentCell: { row: 4, col: 3 } },
        expected: 5,
      }],
      ["returns the current column number", {
        formula: "=COLUMN()",
        cells: referenceCells,
        context: { currentCell: { row: 4, col: 3 } },
        expected: 4,
      }],
      ["spills ROW over multi-cell references", {
        formula: "=ROW(B3:C4)",
        cells: referenceCells,
        expected: matrix([[3], [4]]),
      }],
      ["spills COLUMN over multi-cell references", {
        formula: "=COLUMN(B3:C4)",
        cells: referenceCells,
        expected: matrix([[2, 3]]),
      }],
      ["counts rows in references", {
        formula: "=ROWS(B3:C4)",
        cells: referenceCells,
        expected: 2,
      }],
      ["counts columns in references", {
        formula: "=COLUMNS(B3:C4)",
        cells: referenceCells,
        expected: 2,
      }],
      ["indexes two-dimensional references", {
        formula: "=INDEX(A2:B4, 2, 2)",
        cells: referenceCells,
        expected: 20,
      }],
      ["dereferences R1C1 text references", {
        formula: '=INDIRECT("R1C1",FALSE)',
        cells: referenceCells,
        expected: "Key",
      }],
    ]);
  });

  describe("lifted reference selectors", () => {
    runCases([
      ["lifts ADDRESS selector arguments", {
        formula: "=ADDRESS(A16:A18,B16:B18,C16:C18,D16:D18,E16:E18)",
        cells: liftedAddressCells,
        expected: matrix([
          ["'Sheet One'!$A$1"],
          ["Sheet2!B2"],
          ["Main!R3C[3]"],
        ]),
      }],
      ["lifts ADDRESS defaults", {
        formula: "=ADDRESS(A16:A18,B16:B18)",
        cells: liftedAddressCells,
        expected: matrix([
          ["$A$1"],
          ["$B$2"],
          ["$C$3"],
        ]),
      }],
    ]);
  });

  describe("reference-returning composition", () => {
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

    runCases([
      ["lets SUM consume CHOOSE range references", {
        formula: "=SUM(CHOOSE(2, A1:A3, B1:B3))",
        cells,
        expected: 60,
      }],
      ["lets range operators consume CHOOSE references", {
        formula: "=SUM(C1:CHOOSE(2, D1, E1))",
        cells,
        expected: 375,
      }],
      ["spills ROW over CHOOSE reference results", {
        formula: "=ROW(CHOOSE(2, A2:A3, B2:B3))",
        cells,
        expected: matrix([[2], [3]]),
      }],
      ["counts rows from CHOOSE reference results", {
        formula: "=ROWS(CHOOSE(2, A1:A2, B1:B3))",
        cells,
        expected: 3,
      }],
      ["lets SUM consume whole-column INDEX references", {
        formula: "=SUM(INDEX(A1:B3, 0, 2))",
        cells,
        expected: 60,
      }],
      ["lets SUM consume one-dimensional INDEX references", {
        formula: "=SUM(INDEX(A1:B3, 2))",
        cells,
        expected: 22,
      }],
      ["indexes row vectors with omitted column selectors", {
        formula: "=INDEX(C1:E1, 2)",
        cells,
        expected: 125,
      }],
      ["indexes column vectors with omitted column selectors", {
        formula: "=INDEX(B1:B3, 2)",
        cells,
        expected: 20,
      }],
    ]);
  });

  describe("localized aliases and errors", () => {
    const cells = {
      "0,0": "apples",
      "1,0": "bananas",
      "0,1": 10,
      "1,1": 20,
    };

    runCases([
      ["supports localized ROW aliases", {
        formula: "=LIGNE()",
        cells,
        dialect: { decimalSeparator: "," },
        context: { currentCell: { row: 6, col: 1 } },
        expected: 7,
      }],
      ["returns #REF! for out-of-bounds INDEX rows", {
        formula: "=INDEX(A1:B2, 3, 1)",
        cells,
        expected: err(ErrorType.REF),
      }],
      ["returns #REF! for out-of-bounds INDEX reference selectors", {
        formula: "=SUM(INDEX(A1:B2, 0, 3))",
        cells,
        expected: err(ErrorType.REF),
      }],
    ]);
  });

  describe("INDEX result kinds", () => {
    it("returns reference results for whole-column selections over ranges", () => {
      const cells = {
        "0,0": 1,
        "1,0": 2,
        "2,0": 3,
        "0,1": 10,
        "1,1": 20,
        "2,1": 30,
      };

      const result = evaluateReferenceFormula("INDEX(A1:B3,0,2)", cells);
      expect(isReferenceValue(result)).toBe(true);
      if (!isReferenceValue(result)) {
        throw new Error("Expected a reference result");
      }
      expect(result.height).toBe(3);
      expect(result.width).toBe(1);
      expect(result.values.map((row) => unwrapValue(row[0] ?? null))).toEqual([10, 20, 30]);
    });

    it("returns computed array results for whole-column selections over computed arrays", () => {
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

      const result = evaluateReferenceFormula(
        "INDEX(TAKE(A1:C3,2),0,2)",
        cells,
        referenceArrayRegistry,
      );
      expect(isArrayValue(result)).toBe(true);
      expect(isReferenceValue(result)).toBe(false);
      if (!isArrayValue(result)) {
        throw new Error("Expected a computed array result");
      }
      expect(unwrapMatrix(result.values)).toEqual([[2], [5]]);
    });
  });
});
