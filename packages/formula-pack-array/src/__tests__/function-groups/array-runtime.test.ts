import {captureEvaluationClock} from "@msheet/core/temporal";
import {resolveValueConversion} from "@msheet/formula/coercion";
import { describe, expect, it } from "vitest";
import { ErrorType, SpreadsheetError } from "@msheet/core/errors";
import {
  isNumericValue,
  numberBackend,
  numericToApproxNumber,
} from "@msheet/core/numeric";
import type { CellValue } from "@msheet/core/types";
import type { EvalContext } from "@msheet/formula/eval-context";
import { evaluate } from "@msheet/formula/evaluator";
import { createFormulaFunctionRegistry } from "@msheet/formula/function-registry";
import { parse } from "@msheet/formula/parser";
import {
  isArrayValue,
  materializeFormulaResult,
  type FormulaResult,
} from "@msheet/formula/reference-value";
import { tokenize } from "@msheet/formula/test-utils/conformity";
import { FORMULA_FUNCTION_PACK as AGGREGATES_FORMULA_FUNCTION_PACK } from "@msheet/formula-pack-aggregates";
import { FORMULA_FUNCTION_PACK as LOGICAL_FORMULA_FUNCTION_PACK } from "@msheet/formula-pack-logical";
import { FORMULA_FUNCTION_PACK as REFERENCE_FORMULA_FUNCTION_PACK } from "@msheet/formula-pack-reference";
import { FORMULA_FUNCTION_PACK } from "../../index";

type InputScalar = CellValue | number;

const registry = createFormulaFunctionRegistry([
  FORMULA_FUNCTION_PACK,
  AGGREGATES_FORMULA_FUNCTION_PACK,
  LOGICAL_FORMULA_FUNCTION_PACK,
  REFERENCE_FORMULA_FUNCTION_PACK,
]);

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

function evaluateFormula(input: string, cells: Record<string, InputScalar> = {}) {
  const ast = parse(tokenize(input), { functionRegistry: registry });
  return evaluate(ast, makeContext(cells));
}

function evalScalar(input: string, cells: Record<string, InputScalar> = {}) {
  return unwrapValue(evaluateFormula(input, cells)) as CellValue;
}

function unwrapValue(value: CellValue | FormulaResult): string | number | boolean | null | object {
  const materialized = materializeFormulaResult(value);
  if (isNumericValue(materialized)) return numericToApproxNumber(materialized);
  return materialized;
}

function unwrapMatrix(values: CellValue[][]) {
  return values.map((row) => row.map((cell) => unwrapValue(cell ?? null)));
}

function expectError(value: unknown, type: ErrorType) {
  expect(value).toBeInstanceOf(SpreadsheetError);
  expect((value as SpreadsheetError).type).toBe(type);
}

describe("runtime ownership: array pack", () => {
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

    const result = evaluateFormula('FILTER(B1:B4,(A1:A4="x")*(B1:B4>10),"none")', cells);
    expect(isArrayValue(result)).toBe(true);
    if (!isArrayValue(result)) {
      throw new Error("Expected a computed array result");
    }
    expect(unwrapMatrix(result.values)).toEqual([[30], [40]]);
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

    const result = evaluateFormula("TAKE(A1:C3,-2,2)", cells);
    expect(isArrayValue(result)).toBe(true);
    if (!isArrayValue(result)) {
      throw new Error("Expected a computed array result");
    }
    expect(result.height).toBe(2);
    expect(result.width).toBe(2);
    expect(unwrapMatrix(result.values)).toEqual([[4, 5], [7, 8]]);

    expect(evalScalar("ROWS(TAKE(A1:C3,2))", cells)).toBe(2);
    expect(evalScalar("SUM(TAKE(A1:C3,2))", cells)).toBe(21);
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

    expect(evalScalar("SUM(DROP(A1:C3,1,1))", cells)).toBe(28);
    expect(evalScalar("SUM(DROP(A1:C3,-1,-1))", cells)).toBe(12);
    expect(evalScalar("SUM(DROP(A1:C3,,1))", cells)).toBe(33);
    expect(evalScalar("SUM(CHOOSECOLS(A1:C3,3,1,3))", cells)).toBe(48);
    expect(evalScalar("COLUMNS(CHOOSECOLS(A1:C3,3,1,3))", cells)).toBe(3);
    expect(evalScalar("SUM(CHOOSEROWS(A1:C3,3,1))", cells)).toBe(30);
    expect(evalScalar("ROWS(CHOOSEROWS(A1:C3,-1,-2))", cells)).toBe(2);
    expect(evalScalar("SUM(TAKE(A1:C3,,2))", cells)).toBe(27);
    expect(evalScalar("ROWS(TAKE(A1:C3,,2))", cells)).toBe(3);
  });

  it("supports SEQUENCE defaults, omitted arguments, and downstream scalar consumers", () => {
    let result = evaluateFormula("SEQUENCE(2,3,10,5)");
    expect(isArrayValue(result)).toBe(true);
    if (!isArrayValue(result)) {
      throw new Error("Expected a computed array result");
    }
    expect(unwrapMatrix(result.values)).toEqual([[10, 15, 20], [25, 30, 35]]);

    result = evaluateFormula("SEQUENCE(,4,,2)");
    expect(isArrayValue(result)).toBe(true);
    if (!isArrayValue(result)) {
      throw new Error("Expected a computed array result");
    }
    expect(unwrapMatrix(result.values)).toEqual([[1, 3, 5, 7]]);

    expect(evalScalar("SUM(SEQUENCE(3))")).toBe(6);
    expect(evalScalar("ROWS(SEQUENCE(,4))")).toBe(1);
    expect(evalScalar("COLUMNS(SEQUENCE(,4))")).toBe(4);
    expect(evalScalar("SUM(SEQUENCE(2,2,5,0))")).toBe(20);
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

    const result = evaluateFormula("TRANSPOSE(A1:C2)", cells);
    expect(isArrayValue(result)).toBe(true);
    if (!isArrayValue(result)) {
      throw new Error("Expected a computed array result");
    }
    expect(unwrapMatrix(result.values)).toEqual([[1, 4], [2, 5], [3, 6]]);

    expect(evalScalar("SUM(TRANSPOSE(A1:C2))", cells)).toBe(21);
    expect(evalScalar("ROWS(TRANSPOSE(A1:C2))", cells)).toBe(3);
    expect(evalScalar("COLUMNS(TRANSPOSE(A1:C2))", cells)).toBe(2);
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

    const result = evaluateFormula("HSTACK(A1:B3,D1:E2,G1)", cells);
    expect(isArrayValue(result)).toBe(true);
    if (!isArrayValue(result)) {
      throw new Error("Expected a computed array result");
    }

    expect(unwrapMatrix([result.values[0] ?? []])).toEqual([[1, 2, 10, 20, 100]]);
    expect(unwrapMatrix([(result.values[1] ?? []).slice(0, 4)])).toEqual([[3, 4, 30, 40]]);
    expect(unwrapMatrix([(result.values[2] ?? []).slice(0, 2)])).toEqual([[5, 6]]);
    expectError(result.values[1]?.[4], ErrorType.NA);
    expectError(result.values[2]?.[2], ErrorType.NA);
    expectError(result.values[2]?.[3], ErrorType.NA);
    expectError(result.values[2]?.[4], ErrorType.NA);

    expect(evalScalar("SUM(HSTACK(A1:B2,D1:E2))", cells)).toBe(110);
    expect(evalScalar("ROWS(HSTACK(A1:B3,D1:E2,G1))", cells)).toBe(3);
    expect(evalScalar("COLUMNS(HSTACK(A1:B3,D1:E2,G1))", cells)).toBe(5);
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

    const result = evaluateFormula("VSTACK(A1:B3,D1:F2,H1)", cells);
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
    expectError(result.values[0]?.[2], ErrorType.NA);
    expectError(result.values[1]?.[2], ErrorType.NA);
    expectError(result.values[2]?.[2], ErrorType.NA);
    expectError(result.values[5]?.[1], ErrorType.NA);
    expectError(result.values[5]?.[2], ErrorType.NA);

    expect(evalScalar("SUM(VSTACK(A1:B2,A3:B3))", cells)).toBe(21);
    expect(evalScalar("ROWS(VSTACK(A1:B3,D1:F2,H1))", cells)).toBe(6);
    expect(evalScalar("COLUMNS(VSTACK(A1:B3,D1:F2,H1))", cells)).toBe(3);
  });

  it("supports TOCOL and TOROW flattening semantics, ignore modes, and downstream scalar consumers", () => {
    const cells = {
      "0,0": 1,
      "0,2": 3,
      "1,0": 4,
      "1,1": new SpreadsheetError(ErrorType.NA),
      "1,2": 6,
    };

    let result = evaluateFormula("TOCOL(A1:C2)", cells);
    expect(isArrayValue(result)).toBe(true);
    if (!isArrayValue(result)) {
      throw new Error("Expected a computed array result");
    }
    expect(result.height).toBe(6);
    expect(result.width).toBe(1);
    expect(result.values.map((row) => unwrapValue(row[0] ?? null))).toEqual([
      1,
      0,
      3,
      4,
      expect.any(SpreadsheetError),
      6,
    ]);
    expectError(result.values[4]?.[0], ErrorType.NA);

    result = evaluateFormula("TOCOL(A1:C2,3,TRUE)", cells);
    expect(isArrayValue(result)).toBe(true);
    if (!isArrayValue(result)) {
      throw new Error("Expected a computed array result");
    }
    expect(unwrapMatrix(result.values)).toEqual([[1], [4], [3], [6]]);

    result = evaluateFormula("TOROW(A1:C2,,TRUE)", cells);
    expect(isArrayValue(result)).toBe(true);
    if (!isArrayValue(result)) {
      throw new Error("Expected a computed array result");
    }
    expect(result.height).toBe(1);
    expect(result.width).toBe(6);
    expect(unwrapMatrix(result.values)).toEqual([
      [1, 4, 0, expect.any(SpreadsheetError), 3, 6],
    ]);
    expectError(result.values[0]?.[3], ErrorType.NA);

    expect(evalScalar("SUM(TOROW(A1:C2,3,TRUE))", cells)).toBe(14);
    expect(evalScalar("ROWS(TOCOL(A1:C2,3))", cells)).toBe(4);
    expect(evalScalar("COLUMNS(TOROW(A1:C2,3,TRUE))", cells)).toBe(4);
  });

  it("supports WRAPROWS and WRAPCOLS wrapping, padding, and downstream scalar consumers", () => {
    const cells = {
      "0,0": 1,
      "0,1": 2,
      "0,2": 3,
      "0,3": 4,
      "0,4": 5,
    };

    let result = evaluateFormula('WRAPROWS(A1:E1,3,"x")', cells);
    expect(isArrayValue(result)).toBe(true);
    if (!isArrayValue(result)) {
      throw new Error("Expected a computed array result");
    }
    expect(unwrapMatrix(result.values)).toEqual([[1, 2, 3], [4, 5, "x"]]);

    result = evaluateFormula("WRAPCOLS(A1:E1,2)", cells);
    expect(isArrayValue(result)).toBe(true);
    if (!isArrayValue(result)) {
      throw new Error("Expected a computed array result");
    }
    expect(unwrapMatrix([(result.values[0] ?? []).slice(0, 3)])).toEqual([[1, 3, 5]]);
    expect(unwrapMatrix([(result.values[1] ?? []).slice(0, 2)])).toEqual([[2, 4]]);
    expectError(result.values[1]?.[2], ErrorType.NA);

    expect(evalScalar("SUM(WRAPROWS(A1:E1,2,0))", cells)).toBe(15);
    expect(evalScalar('SUM(WRAPCOLS(A1:E1,2,""))', cells)).toBe(15);
    expect(evalScalar("ROWS(WRAPROWS(A1:E1,3))", cells)).toBe(2);
    expect(evalScalar("COLUMNS(WRAPCOLS(A1:E1,2))", cells)).toBe(3);
    expect(evalScalar("COLUMNS(WRAPROWS(A1:E1,9))", cells)).toBe(5);
    expect(evalScalar("ROWS(WRAPCOLS(A1:E1,9))", cells)).toBe(5);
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

    let result = evaluateFormula("MAKEARRAY(2,3,LAMBDA(r,c,r*c))", cells);
    expect(isArrayValue(result)).toBe(true);
    if (!isArrayValue(result)) {
      throw new Error("Expected a computed array result");
    }
    expect(unwrapMatrix(result.values)).toEqual([[1, 2, 3], [2, 4, 6]]);

    result = evaluateFormula("BYROW(A1:C2,LAMBDA(row,MAX(row)))", cells);
    expect(isArrayValue(result)).toBe(true);
    if (!isArrayValue(result)) {
      throw new Error("Expected a computed array result");
    }
    expect(unwrapMatrix(result.values)).toEqual([[3], [6]]);

    result = evaluateFormula("BYCOL(A1:C2,LAMBDA(col,MAX(col)))", cells);
    expect(isArrayValue(result)).toBe(true);
    if (!isArrayValue(result)) {
      throw new Error("Expected a computed array result");
    }
    expect(unwrapMatrix(result.values)).toEqual([[4, 5, 6]]);

    expect(evalScalar("SUM(MAKEARRAY(2,3,LAMBDA(r,c,r*c)))", cells)).toBe(18);
    expect(evalScalar("SUM(BYROW(A1:C2,LAMBDA(row,MAX(row))))", cells)).toBe(9);
    expect(evalScalar("SUM(BYCOL(A1:C2,LAMBDA(col,MAX(col))))", cells)).toBe(15);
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

    let result = evaluateFormula("MAP(A1:C2,LAMBDA(a,a*2))", cells);
    expect(isArrayValue(result)).toBe(true);
    if (!isArrayValue(result)) {
      throw new Error("Expected a computed array result");
    }
    expect(unwrapMatrix(result.values)).toEqual([[2, 4, 6], [8, 10, 12]]);

    result = evaluateFormula("MAP(A1:C2,D1:F2,LAMBDA(a,b,a+b))", cells);
    expect(isArrayValue(result)).toBe(true);
    if (!isArrayValue(result)) {
      throw new Error("Expected a computed array result");
    }
    expect(unwrapMatrix(result.values)).toEqual([[11, 22, 33], [44, 55, 66]]);

    result = evaluateFormula("SCAN(1,A1:C2,LAMBDA(a,b,a*b))", cells);
    expect(isArrayValue(result)).toBe(true);
    if (!isArrayValue(result)) {
      throw new Error("Expected a computed array result");
    }
    expect(unwrapMatrix(result.values)).toEqual([[1, 2, 6], [24, 120, 720]]);

    result = evaluateFormula("SCAN(,A1:C2,LAMBDA(a,b,a+b))", cells);
    expect(isArrayValue(result)).toBe(true);
    if (!isArrayValue(result)) {
      throw new Error("Expected a computed array result");
    }
    expect(unwrapMatrix(result.values)).toEqual([[1, 3, 6], [10, 15, 21]]);

    expect(evalScalar("SUM(MAP(A1:C2,LAMBDA(a,a^2)))", cells)).toBe(91);
    expect(evalScalar("REDUCE(,A1:C2,LAMBDA(a,b,a+b^2))", cells)).toBe(91);
    expect(evalScalar("REDUCE(10,A1:C2,LAMBDA(a,b,a+b))", cells)).toBe(31);
    expect(evalScalar("SUM(SCAN(0,A1:C2,LAMBDA(a,b,a+b)))", cells)).toBe(56);
    expect(evalScalar("ROWS(SCAN(1,A1:C2,LAMBDA(a,b,a*b)))", cells)).toBe(2);
    expect(evalScalar("COLUMNS(MAP(A1:C2,D1:F2,LAMBDA(a,b,a+b)))", cells)).toBe(3);
  });

  it("returns spreadsheet errors for invalid array arity", () => {
    [
      "SEQUENCE()",
      "SEQUENCE(0)",
      "SEQUENCE(2,-1)",
      "TRANSPOSE()",
      "HSTACK()",
      "VSTACK()",
      "TOCOL()",
      "TOROW()",
      "WRAPROWS()",
      "WRAPCOLS()",
      "MAKEARRAY()",
      "BYROW()",
      "BYCOL()",
      "MAP()",
      "REDUCE()",
      "SCAN()",
    ].forEach((formula) => {
      expectError(evalScalar(formula, {}), ErrorType.VALUE);
    });

    expectError(evalScalar("TOCOL(A1:B2,4)", { "0,0": 1 }), ErrorType.VALUE);
    expectError(evalScalar("TOROW(A1:B2,3)", {
      "0,1": new SpreadsheetError(ErrorType.NA),
    }), ErrorType.CALC);
  });

  it("returns spreadsheet errors for invalid shaping coordinates", () => {
    const cells = {
      "0,0": 1,
      "0,1": 2,
      "1,0": 3,
      "1,1": 4,
    };

    expectError(evalScalar("TAKE(A1:B2,0)", cells), ErrorType.CALC);
    expectError(evalScalar("DROP(A1:B2,2)", cells), ErrorType.CALC);
    expectError(evalScalar("CHOOSECOLS(A1:B2,0)", cells), ErrorType.VALUE);
    expectError(evalScalar("CHOOSEROWS(A1:B2,3)", cells), ErrorType.VALUE);
    expectError(evalScalar("WRAPROWS(A1:B2,2)", cells), ErrorType.VALUE);
    expectError(evalScalar("WRAPCOLS(A1:B1,0)", { "0,0": 1, "0,1": 2 }), ErrorType.NUM);
    expectError(evalScalar("MAKEARRAY(0,2,LAMBDA(r,c,1))", cells), ErrorType.VALUE);
    expectError(evalScalar("MAKEARRAY(2,2,1)", cells), ErrorType.VALUE);
    expectError(evalScalar("BYROW(A1:B2,1)", cells), ErrorType.CALC);
    expectError(evalScalar("BYCOL(A1:B2,LAMBDA(x,y,1))", cells), ErrorType.VALUE);
    expectError(evalScalar("BYROW(A1:B2,LAMBDA(x,x))", cells), ErrorType.CALC);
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

    expectError(evalScalar("MAP(A1:B2,C1:C2,LAMBDA(a,b,a+b))", cells), ErrorType.VALUE);
    expectError(evalScalar("MAP(A1:B2,LAMBDA(a,A1:B2))", cells), ErrorType.CALC);
    expectError(evalScalar("REDUCE(0,A1:B2,1)", cells), ErrorType.VALUE);
    expectError(evalScalar("REDUCE(0,A1:B2,LAMBDA(a,a))", cells), ErrorType.VALUE);
    expectError(evalScalar("SCAN(0,A1:B2,1)", cells), ErrorType.VALUE);
    expectError(evalScalar("SCAN(0,A1:B2,LAMBDA(a,b,A1:B2))", cells), ErrorType.CALC);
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

    let result = evaluateFormula("SORT(A1:B3)", cells);
    expect(isArrayValue(result)).toBe(true);
    if (!isArrayValue(result)) {
      throw new Error("Expected a computed array result");
    }
    expect(unwrapMatrix(result.values)).toEqual([[1, "c"], [2, "b"], [2, "a"]]);

    expect(evalScalar("SUM(SORT(A1:B3,2,-1))", cells)).toBe(5);

    result = evaluateFormula("SORT(A1:B3,2,-1)", cells);
    expect(isArrayValue(result)).toBe(true);
    if (!isArrayValue(result)) {
      throw new Error("Expected a computed array result");
    }
    expect(unwrapMatrix(result.values)).toEqual([[1, "c"], [2, "b"], [2, "a"]]);

    result = evaluateFormula("SORT(A5:C6,2,1,TRUE)", cells);
    expect(isArrayValue(result)).toBe(true);
    if (!isArrayValue(result)) {
      throw new Error("Expected a computed array result");
    }
    expect(unwrapMatrix(result.values)).toEqual([[7, 8, 9], ["a", "b", "c"]]);

    result = evaluateFormula("SORTBY(A1:B3,B1:B3,1,A1:A3,-1)", cells);
    expect(isArrayValue(result)).toBe(true);
    if (!isArrayValue(result)) {
      throw new Error("Expected a computed array result");
    }
    expect(unwrapMatrix(result.values)).toEqual([[2, "a"], [2, "b"], [1, "c"]]);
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

    let result = evaluateFormula("UNIQUE(A1:B4)", cells);
    expect(isArrayValue(result)).toBe(true);
    if (!isArrayValue(result)) {
      throw new Error("Expected a computed array result");
    }
    expect(unwrapMatrix(result.values)).toEqual([[1, "red"], [2, "blue"], [3, "blue"]]);

    result = evaluateFormula("UNIQUE(A1:B4,FALSE,TRUE)", cells);
    expect(isArrayValue(result)).toBe(true);
    if (!isArrayValue(result)) {
      throw new Error("Expected a computed array result");
    }
    expect(unwrapMatrix(result.values)).toEqual([[2, "blue"], [3, "blue"]]);

    result = evaluateFormula("UNIQUE(A6:C7,TRUE)", cells);
    expect(isArrayValue(result)).toBe(true);
    if (!isArrayValue(result)) {
      throw new Error("Expected a computed array result");
    }
    expect(unwrapMatrix(result.values)).toEqual([["x", "y"], [1, 2]]);
    expect(evalScalar("COLUMNS(UNIQUE(A6:C7,TRUE,TRUE))", cells)).toBe(1);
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

    let result = evaluateFormula("FILTER(A1:D2,A3:D3)", cells);
    expect(isArrayValue(result)).toBe(true);
    if (!isArrayValue(result)) {
      throw new Error("Expected a computed array result");
    }
    expect(unwrapMatrix(result.values)).toEqual([[10, 30], ["a", "c"]]);

    result = evaluateFormula("SORT(A5:D6,2,1,TRUE)", cells);
    expect(isArrayValue(result)).toBe(true);
    if (!isArrayValue(result)) {
      throw new Error("Expected a computed array result");
    }
    expect(unwrapMatrix(result.values)).toEqual([[1, 2, 3, 4], ["a", "b", "c", "d"]]);

    result = evaluateFormula("SORTBY(A8:D9,A11:D11,-1)", cells);
    expect(isArrayValue(result)).toBe(true);
    if (!isArrayValue(result)) {
      throw new Error("Expected a computed array result");
    }
    expect(unwrapMatrix(result.values)).toEqual([[7, 6, 9, 8], ["x", "z", "w", "y"]]);

    result = evaluateFormula("UNIQUE(A13:D14,TRUE)", cells);
    expect(isArrayValue(result)).toBe(true);
    if (!isArrayValue(result)) {
      throw new Error("Expected a computed array result");
    }
    expect(unwrapMatrix(result.values)).toEqual([["x", "y", "z"], [1, 2, 3]]);
  });

  it("returns spreadsheet errors for invalid SORT, SORTBY, and UNIQUE inputs", () => {
    const cells = {
      "0,0": 1,
      "0,1": 2,
      "1,0": 1,
      "1,1": 2,
      "0,2": 10,
    };

    expectError(evalScalar("SORT(A1:B2,3)", cells), ErrorType.VALUE);
    expectError(evalScalar("SORT(A1:B2,1,0)", cells), ErrorType.VALUE);
    expectError(evalScalar("SORTBY(A1:B2,C1:C1)", cells), ErrorType.VALUE);
    expectError(evalScalar("UNIQUE(A1:B2,FALSE,TRUE)", cells), ErrorType.CALC);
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

    const result = evaluateFormula('FILTER(B1:B4,A1:A4="x")', cells);
    expect(isArrayValue(result)).toBe(true);
    if (!isArrayValue(result)) {
      throw new Error("Expected a computed array result");
    }
    expect(unwrapMatrix(result.values)).toEqual([[10], [30], [40]]);

    expect(evalScalar('SUM(TAKE(FILTER(B1:B4,A1:A4="x"),2))', cells)).toBe(40);
  });

  it("returns spreadsheet errors or if_empty values for empty FILTER results", () => {
    const cells = {
      "0,0": "x",
      "0,1": 10,
      "1,0": "y",
      "1,1": 20,
    };

    expectError(evalScalar('FILTER(B1:B2,A1:A2="z")', cells), ErrorType.CALC);
    expect(evalScalar('FILTER(B1:B2,A1:A2="z","none")', cells)).toBe("none");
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

    expectError(evalScalar("FILTER(A1:B3,A1:A2>0)", cells), ErrorType.VALUE);
  });
});
