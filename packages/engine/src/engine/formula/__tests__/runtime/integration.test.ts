import { describe, it, expect } from "vitest";
import { tokenize } from "../../tokenizer";
import { parse } from "../../parser";
import { evaluate, EvalContext } from "../../evaluator";
import type { CellValue } from "@msheet/core/types";
import { numberBackend } from "@msheet/core/numeric";
import { unwrapCellValue } from "../../../../test-utils/cell-values";

/** Create a context from a grid of values (row-major, starting at A1) */
function toCellValue(value: CellValue | number): CellValue {
  return typeof value === "number" ? numberBackend.fromNumber(value) : value;
}

function makeGrid(rows: Array<Array<CellValue | number>>): EvalContext {
  const cells = new Map<string, CellValue>();
  for (let r = 0; r < rows.length; r++) {
    for (let c = 0; c < rows[r].length; c++) {
      if (rows[r][c] !== null) {
        cells.set(`${r},${c}`, toCellValue(rows[r][c]));
      }
    }
  }

  return {
    currentSheet: "Sheet1",
    numeric: numberBackend,
    getCellValue(_sheet: string, row: number, col: number): CellValue {
      return cells.get(`${row},${col}`) ?? null;
    },
    getRangeValues(_sheet: string, startRow: number, startCol: number, endRow: number, endCol: number): CellValue[][] {
      const result: CellValue[][] = [];
      for (let r = startRow; r <= endRow; r++) {
        const row: CellValue[] = [];
        for (let c = startCol; c <= endCol; c++) {
          row.push(cells.get(`${r},${c}`) ?? null);
        }
        result.push(row);
      }
      return result;
    },
  };
}

function evalFormula(input: string, ctx: EvalContext): CellValue {
  const ast = parse(tokenize(input));
  return unwrapCellValue(evaluate(ast, ctx)) as CellValue;
}

describe("integration: full formula pipeline", () => {
  const grid = makeGrid([
    [10,  20,   30],   // A1=10, B1=20, C1=30
    [5,   15,   25],   // A2=5,  B2=15, C2=25
    [1,   2,    3],    // A3=1,  B3=2,  C3=3
    [0,   null, "hi"], // A4=0,  B4=empty, C4="hi"
  ]);

  it("simple cell arithmetic: =A1+B1*C1", () => {
    expect(evalFormula("A1+B1*C1", grid)).toBe(610); // 10 + 20*30
  });

  it("SUM over a column: =SUM(A1:A4)", () => {
    expect(evalFormula("SUM(A1:A4)", grid)).toBe(16); // 10+5+1+0
  });

  it("AVERAGE: =AVERAGE(B1:B3)", () => {
    expect(evalFormula("AVERAGE(B1:B3)", grid)).toBeCloseTo(12.333, 2); // (20+15+2)/3
  });

  it("nested IF with comparison: =IF(A1>A2, SUM(A1:A3), 0)", () => {
    expect(evalFormula("IF(A1>A2, SUM(A1:A3), 0)", grid)).toBe(16);
  });

  it("string concat: =CONCATENATE(C4, \" \", UPPER(C4))", () => {
    expect(evalFormula('CONCATENATE(C4, " ", UPPER(C4))', grid)).toBe("hi HI");
  });

  it("complex nested: =ROUND(AVG(A1:A3) * POWER(2, 3), 1)", () => {
    // AVG(10,5,1) = 5.333..., * 8 = 42.666..., ROUND to 1 decimal = 42.7
    expect(evalFormula("ROUND(AVG(A1:A3) * POWER(2, 3), 1)", grid)).toBe(42.7);
  });

  it("handles empty cell in arithmetic: =B4 + 1", () => {
    expect(evalFormula("B4 + 1", grid)).toBe(1);
  });

  it("MOD and comparison: =IF(MOD(A1, 3) = 1, TRUE, FALSE)", () => {
    expect(evalFormula("IF(MOD(A1, 3) = 1, TRUE, FALSE)", grid)).toBe(true);
  });

  it("mixed SUM with single values: =SUM(A1, B1, 5)", () => {
    expect(evalFormula("SUM(A1, B1, 5)", grid)).toBe(35);
  });

  it("string operations: =LEFT(C4, 1) & RIGHT(C4, 1)", () => {
    expect(evalFormula('LEFT(C4, 1) & RIGHT(C4, 1)', grid)).toBe("hi");
  });
});
