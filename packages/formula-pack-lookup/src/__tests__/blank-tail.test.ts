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
import { materializeFormulaResult } from "@msheet/formula/reference-value";
import { FORMULA_FUNCTION_PACK } from "../index";

// A: unsorted text and numbers with a blank gap; B: values; every row past 12 is blank.
const HEIGHT = 3000;
const columns: CellValue[][] = [
  ["b", "a", null, "c", 5, "a", 2, null, "z", 9, "x", null],
  [10, 20, 30, 40, 50, 60, 70, 80, 90, 100, 110, 120].map(value => numberBackend.fromNumber(value)),
];
const value = (row: number, col: number): CellValue => columns[col]?.[row] ?? null;

function run(source: string, extent: boolean) {
  let reads = 0;
  const context: EvalContext = {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend),
    currentSheet: "S", numeric: numberBackend,
    functionRegistry: createFormulaFunctionRegistry([FORMULA_FUNCTION_PACK]),
    getCellValue: (_sheet, row, col) => value(row, col),
    getRangeValues: (_sheet, top, left, bottom, right) => Array.from({ length: bottom - top + 1 }, (_, row) =>
      Array.from({ length: right - left + 1 }, (_, col) => { reads++; return value(top + row, left + col); })),
    ...(extent ? { getRangeExtent: (_sheet: string, top: number, _left: number, bottom: number) => Math.min(bottom, Math.max(top - 1, 11)) } : {}),
  };
  return { result: materializeFormulaResult(evaluate(parse(tokenize(source), { functionRegistry: context.functionRegistry }), context)), reads };
}

const keys = ['"a"', '"c"', '"z"', '"zz"', "5", "9", "100", '"*"', '"x*"', '"?"', "TRUE", '""', "A12"];
const formulas = keys.flatMap(key => [
  `MATCH(${key},A1:A${HEIGHT},0)`, `MATCH(${key},A1:A${HEIGHT},1)`, `MATCH(${key},A1:A${HEIGHT},-1)`, `MATCH(${key},A1:A${HEIGHT})`,
  `VLOOKUP(${key},A1:B${HEIGHT},2,FALSE)`, `VLOOKUP(${key},A1:B${HEIGHT},2)`,
  `XMATCH(${key},A1:A${HEIGHT})`, `XMATCH(${key},A1:A${HEIGHT},0,-1)`, `XMATCH(${key},A1:A${HEIGHT},2)`, `XMATCH(${key},A1:A${HEIGHT},1)`,
  `XMATCH(${key},A1:A${HEIGHT},-1)`, `XMATCH(${key},A1:A${HEIGHT},0,2)`,
  `XLOOKUP(${key},A1:A${HEIGHT},B1:B${HEIGHT})`, `XLOOKUP(${key},A1:A${HEIGHT},B1:B${HEIGHT},"nf",0,-1)`,
  `XLOOKUP(${key},A1:A${HEIGHT},B1:B${HEIGHT},"nf",2)`, `XLOOKUP(${key},A1:A${HEIGHT},B1:B${HEIGHT},"nf",1)`,
  `XLOOKUP(${key},A1:A${HEIGHT},B1:B${HEIGHT - 1})`, `XLOOKUP(${key},A1:A${HEIGHT},A1:B${HEIGHT})`,
]);
it.each(formulas)("reads only the used rows without changing %s", source => {
  const dense = run(source, false), fast = run(source, true);
  expect(fast.result).toEqual(dense.result);
});

it("reads far fewer cells for eligible searches", () => {
  for (const source of [`MATCH("c",A1:A${HEIGHT},0)`, `VLOOKUP(9,A1:B${HEIGHT},2,FALSE)`, `MATCH("zz",A1:A${HEIGHT})`, `XLOOKUP("x",A1:A${HEIGHT},B1:B${HEIGHT})`])
    expect(run(source, true).reads, source).toBeLessThan(run(source, false).reads / 10);
});
