import {expect, it} from "vitest";
import {numberBackend} from "@msheet/core/numeric";
import {captureEvaluationClock} from "@msheet/core/temporal";
import type {CellValue} from "@msheet/core/types";
import {resolveValueConversion} from "@msheet/formula/coercion";
import type {EvalContext} from "@msheet/formula/eval-context";
import {evaluate} from "@msheet/formula/evaluator";
import {createFormulaFunctionRegistry} from "@msheet/formula/function-registry";
import {parse} from "@msheet/formula/parser";
import {tokenize} from "@msheet/formula/test-utils/conformity";
import {FORMULA_FUNCTION_PACK} from "../index";

const registry = createFormulaFunctionRegistry([FORMULA_FUNCTION_PACK]);
function result(formula: string, excluded?: "hidden" | "filtered") {
  const cells: Record<string, CellValue> = {
    "2,6": numberBackend.fromNumber(0.5), "3,6": numberBackend.fromNumber(-0.4),
    "4,6": numberBackend.fromNumber(-0.1), "5,6": numberBackend.fromNumber(7),
    "0,7": "a", "1,7": "a", "2,7": "a", "3,7": "ignored text",
  };
  const read = (row: number, col: number) => cells[`${row},${col}`] ?? null;
  const context: EvalContext = {
    numeric: numberBackend, currentSheet: "Sheet1", functionRegistry: registry,
    clock: captureEvaluationClock(new Date("2026-12-16T12:00:00Z")),
    conversion: resolveValueConversion({locale: "en-US"}, numberBackend),
    getCellValue: (_sheet, row, col) => read(row, col),
    getRangeValues: (_sheet, top, left, bottom, right) => Array.from({length: bottom - top + 1},
      (_, row) => Array.from({length: right - left + 1}, (_, col) => read(top + row, left + col))),
    isRowManuallyHidden: (_sheet, row) => excluded === "hidden" && row === 5,
    isRowFiltered: (_sheet, row) => excluded === "filtered" && row === 5,
  };
  const value = evaluate(parse(tokenize(formula.slice(1)), {functionRegistry: registry}), context);
  expect(value).toMatchObject({kind: "number"});
  if (value === null || typeof value !== "object" || !("kind" in value) || value.kind !== "number")
    throw Error("Expected numeric aggregate result");
  return value.value;
}

// Excel 16.115.2 Mac, 2026-12-16. toBe uses Object.is, including positive zero.
it.each([
  ["=SUM(0.5,-0.4,-0.1)", 0],
  ["=SUM(0.5,-0.4,-0.1,1E-20)", -2.7745575615628914e-17],
  ["=SUM(1E-20,0.5,-0.4,-0.1)", 0],
  ["=SUM({0.5,-0.4,-0.1})", 0],
  ["=SUM(G3:G5)", 0],
  ["=1*SUM(0.5,-0.4,-0.1)", 0],
  ["=SUM(0.5,-0.4,-0.1)*1", 0],
  ["=SUM(1+1E-15,-1)", 0],
  ["=SUM(1+3E-15,-1)", 3.1086244689504383e-15],
  ["=SUM(1+6E-15,-1)", 5.995204332975845e-15],
  ["=SUM(0.5,-0.4,-0.1,J1)", 0],
  ["=SUBTOTAL(9,G3:G5)", 0],
  ["=AGGREGATE(9,4,G3:G5)", 0],
] as const)("snaps only the last numeric step: %s", (formula, expected) => {
  expect(result(formula)).toBe(expected);
});

it.each(["0", "FALSE", '"0"'])("keeps a real trailing zero step after direct coercion: %s", zero => {
  expect(result(`=SUM(0.5,-0.4,-0.1,${zero})`)).toBe(-2.7755575615628914e-17);
});

// Inferred from NZ-1's maximum-operand binade rule, shared by SUM's last step.
it("snaps a last step straddling a binade", () => {
  expect(result("=SUM(1,-(1-12*2^-53))")).toBe(0);
});

it("collects a computed 2-D array in row-major order", () => {
  expect(result("=SUM({0.5,-0.1;-0.4,1E-20})")).toBe(1e-20);
});

// Inferred: SUBTOTAL 109 normalises to 9; excluded rows/text/blanks are not steps.
it("uses SUBTOTAL 109's visible last numeric value", () => {
  expect(result("=SUBTOTAL(109,G3:G5)")).toBe(0);
});
it.each(["hidden", "filtered"] as const)("excludes a trailing %s row before the last step", excluded => {
  expect(result("=SUBTOTAL(109,G3:G6)", excluded)).toBe(0);
});
it("skips referenced text and has no step with zero or one collected numbers", () => {
  expect(result("=SUM(G3:G5,H4)")).toBe(0);
  expect(result("=SUM(J1:J2)")).toBe(0);
  expect(result("=SUM(1E-20,J1)")).toBe(1e-20);
});

// SUMIF(S)/SUMPRODUCT do not snap (probed for SUMIF and SUMPRODUCT).
// AVERAGE, AVERAGEIF(S), AVERAGEA and PERCENTOF unchanged: inferred, not probed.
it.each([
  ['=SUMIF(H1:H3,"a",G3:G5)', -2.7755575615628914e-17],
  ['=SUMIFS(G3:G5,H1:H3,"a")', -2.7755575615628914e-17],
  ["=SUMPRODUCT(G3:G5)", -2.7755575615628914e-17],
  ["=AVERAGE(0.5,-0.4,-0.1)*3", -2.7755575615628914e-17],
  ['=AVERAGEIF(H1:H3,"a",G3:G5)*3', -2.7755575615628914e-17],
  ['=AVERAGEIFS(G3:G5,H1:H3,"a")*3', -2.7755575615628914e-17],
  ["=AVERAGEA(G3:G5)*3", -2.7755575615628914e-17],
  ["=PERCENTOF(G3:G5,1)", -2.7755575615628914e-17],
  ["=PERCENTOF(1,G3:G5)", -36028797018963970],
] as const)("preserves unsnapped accumulation: %s", (formula, expected) => {
  expect(result(formula)).toBe(expected);
});
