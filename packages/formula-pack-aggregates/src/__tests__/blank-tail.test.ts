import {captureEvaluationClock} from "@msheet/core/temporal";
import {resolveValueConversion} from "@msheet/formula/coercion";
import { expect, it } from "vitest";
import { numberBackend } from "@msheet/core/numeric";
import type { CellValue } from "@msheet/core/types";
import { evaluate } from "@msheet/formula/evaluator";
import type { EvalContext } from "@msheet/formula/eval-context";
import { createFormulaFunctionRegistry } from "@msheet/formula/function-registry";
import { parse } from "@msheet/formula/parser";
import { tokenize } from "@msheet/formula/test-utils/conformity";
import { markBlankTail, materializeFormulaResult } from "@msheet/formula/reference-value";
import { FORMULA_FUNCTION_PACK } from "../index";

// A host with values in rows 1..10 only (A: criteria, B: longer sums, C: shorter).
const HEIGHT = 2000;
const value = (row: number, col: number): CellValue =>
  col === 0 ? (row < 4 ? ["x", 3, "", 0][row] : null)
  : col === 1 ? (row < 10 ? numberBackend.fromNumber(row + 1) : null)
  : col === 2 ? (row < 2 ? "y" : null) : null;
const lastRow = (left: number, right: number) => Math.max(...[3, 9, 1].slice(left, right + 1));

function run(source: string, host: "dense" | "tail" | "extent") {
  let reads = 0;
  const context: EvalContext = {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend),
    currentSheet: "S", numeric: numberBackend,
    functionRegistry: createFormulaFunctionRegistry([FORMULA_FUNCTION_PACK]),
    getCellValue: (_sheet, row, col) => value(row, col),
    getRangeValues: (_sheet, top, left, bottom, right) => {
      const rows: CellValue[][] = [], last = host === "dense" ? bottom : Math.min(bottom, lastRow(left, right));
      for (let row = top; row <= last; row++) {
        const line: CellValue[] = [];
        for (let col = left; col <= right; col++, reads++) line.push(value(row, col));
        rows.push(line);
      }
      const blank = Object.freeze(Array.from({ length: right - left + 1 }, () => null)) as CellValue[];
      const start = rows.length;
      while (rows.length < bottom - top + 1) rows.push(blank);
      if (start < rows.length) markBlankTail(rows, start);
      return rows;
    },
    ...(host === "extent" ? { getRangeExtent: (_sheet: string, top: number, left: number, bottom: number, right: number) =>
      Math.min(bottom, Math.max(top - 1, lastRow(left, right))) } : {}),
  };
  return { result: materializeFormulaResult(evaluate(parse(tokenize(source), { functionRegistry: context.functionRegistry }), context)), reads };
}

it.each([
  `SUMIF(A1:A${HEIGHT},"",B1:B${HEIGHT})`, `SUMIF(A1:A${HEIGHT},"x",B1:B${HEIGHT})`, `SUMIF(A2:A${HEIGHT},">0",B1:B${HEIGHT - 1})`,
  `COUNTIF(A1:A${HEIGHT},"")`, `COUNTIF(A1:A${HEIGHT},"<>")`, `COUNTIF(A1:A${HEIGHT},"<>x")`, `COUNTIF(A1:A${HEIGHT},0)`,
  `COUNTIFS(A1:A${HEIGHT},"",C1:C${HEIGHT},"")`, `SUMIFS(B1:B${HEIGHT},A1:A${HEIGHT},"",C1:C${HEIGHT},"")`,
  `AVERAGEIF(A1:A${HEIGHT},"",B1:B${HEIGHT})`, `AVERAGEIFS(B1:B${HEIGHT},C1:C${HEIGHT},"")`,
  `MAXIFS(B1:B${HEIGHT},A1:A${HEIGHT},"")`, `MINIFS(B1:B${HEIGHT},C1:C${HEIGHT},"")`,
  `SUM(B1:B${HEIGHT})`, `COUNT(A1:B${HEIGHT})`, `COUNTA(A1:C${HEIGHT})`, `COUNTBLANK(A1:C${HEIGHT})`, `AVERAGE(B1:B${HEIGHT})`,
])("skips the blank tail without changing %s", source => {
  const dense = run(source, "dense"), tail = run(source, "tail"), extent = run(source, "extent");
  expect(tail.result).toEqual(dense.result);
  expect(extent.result).toEqual(dense.result);
  expect(extent.reads).toBeLessThan(dense.reads / 10);
});
