import {captureEvaluationClock} from "@msheet/core/temporal";
import {resolveValueConversion} from "@msheet/formula/coercion";
import {expect, it} from "vitest";
import {runAuditCase, err, matrix, ErrorType} from "./harness";

// Excel 16.114.1, 2026-11-04 (L0b and loc11), generated scratch cells only.
const cells = {"0,0": "2,5", "3,0": "a", "4,0": true, "5,0": "", "7,0": "TRUE", "9,0": "FALSE"};
it.each([
  ['=IF("TRUE",1,0)', 1], ['=IF("true",1,0)', 1], ['=IF(A8,1,0)', 1],
  ['=IF("FALSE",1,0)', 0], ['=IF(A10,1,0)', 0],
  ['=IF("",1,0)', err(ErrorType.VALUE)], ['=IF(A6,1,0)', err(ErrorType.VALUE)],
  ['=IF(A20,1,0)', 0],
  ['=IF("a",1,0)', err(ErrorType.VALUE)], ['=IF("1",1,0)', err(ErrorType.VALUE)],
  ['=IF("0",1,0)', err(ErrorType.VALUE)], ['=IF("yes",1,0)', err(ErrorType.VALUE)],
  ['=IF(" TRUE ",1,0)', err(ErrorType.VALUE)], ['=IF(A1,1,0)', err(ErrorType.VALUE)],
  ['=IFERROR(IF("a",1,0),"err")', "err"],
  ['=IF(0.0001,1,0)', 1], ['=IF(-1,1,0)', 1],
  ['=IF(#N/A,1,0)', err(ErrorType.NA)], ['=IF(1/0,1,0)', err(ErrorType.DIV0)],
  ['=NOT("TRUE")', false], ['=NOT("FALSE")', true], ['=NOT(A20)', true],
  ['=NOT("")', err(ErrorType.VALUE)], ['=NOT(A6)', err(ErrorType.VALUE)],
  ['=NOT(A4)', err(ErrorType.VALUE)], ['=NOT(A1)', err(ErrorType.VALUE)],
  ['=IFS(1,"x")', "x"], ['=IFS("TRUE","x")', "x"],
  ['=IFS("FALSE","x",TRUE,"y")', "y"], ['=IFS(A20,"x",TRUE,"y")', "y"],
  ['=IFS("a","x")', err(ErrorType.VALUE)], ['=IFS(A6,"x",TRUE,"y")', err(ErrorType.VALUE)],
  ['=AND("a",TRUE)', true], ['=OR("a",FALSE)', false], ['=XOR("a",TRUE)', true],
  ['=AND("TRUE",FALSE)', false], ['=OR("FALSE")', false], ['=XOR("TRUE")', true],
  ['=AND(1,"1")', true], ['=AND("")', err(ErrorType.VALUE)], ['=OR("")', err(ErrorType.VALUE)],
  ['=AND(A8)', err(ErrorType.VALUE)], ['=OR(A10)', err(ErrorType.VALUE)], ['=AND(A20)', err(ErrorType.VALUE)],
  ['=AND(A4,TRUE)', true],
  ['=AND({"TRUE"})', err(ErrorType.VALUE)], ['=AND({"TRUE",FALSE})', false],
  ['=AND(A8&"")', true], ['=AND(IF(1,"TRUE"))', true],
  ['=LET(x,A8,AND(x))', err(ErrorType.VALUE)],
] as const)("Excel logical coercion %s", (formula, expected) => runAuditCase({formula, cells, expected}));

it("skips referenced text in mixed ranges", () => {
  // The probe ranges also contain a FALSE boolean, independently of text FALSE.
  runAuditCase({formula: '=AND(A1:A10)', cells: {...cells, "6,0": false}, expected: false});
  runAuditCase({formula: '=OR(A6:A8)', cells: {...cells, "6,0": false}, expected: false});
});

it("lifts IF and NOT over text, logicals, blank and empty-string cells", () => {
  const grid = [["a"], [true], [null], [""]];
  runAuditCase({formula: '=IF(A1:A4,1,0)', grid,
    expected: matrix([[err(ErrorType.VALUE)], [1], [0], [err(ErrorType.VALUE)]])});
  runAuditCase({formula: '=NOT(A1:A4)', grid,
    expected: matrix([[err(ErrorType.VALUE)], [false], [true], [err(ErrorType.VALUE)]])});
  runAuditCase({formula: '=IF({"a",TRUE},1,0)', expected: matrix([[err(ErrorType.VALUE), 1]])});
});

it("lifts IFS with numeric conditions", () => {
  runAuditCase({formula: '=IFS(A1:A4,"x",TRUE,"y")', grid: [[1], [0], ["FALSE"], [""]],
    expected: matrix([["x"], ["y"], ["y"], [err(ErrorType.VALUE)]])});
});

it("classifies evaluated references independently of argument syntax", async () => {
  const {createFormulaFunctionRegistry} = await import("@msheet/formula/function-registry");
  const {evaluate} = await import("@msheet/formula/evaluator");
  const {parse} = await import("@msheet/formula/parser");
  const {tokenize} = await import("@msheet/formula/test-utils/conformity");
  const {createReferenceValue} = await import("@msheet/formula/reference-value");
  const {numberBackend} = await import("@msheet/core/numeric");
  const {FORMULA_FUNCTION_PACK} = await import("../index");
  const reference = createReferenceValue({sheet: "S", startRow: 0, startCol: 0, height: 1, width: 1, values: [["TRUE"]]});
  const functionRegistry = createFormulaFunctionRegistry([FORMULA_FUNCTION_PACK, {functions: [{
    id: "reftext", canonicalName: "REFTEXT", category: "test", impl: () => reference,
  }]}]);
  const ctx = {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), functionRegistry, numeric: numberBackend, currentSheet: "S", names: {NM: reference},
    getCellValue: () => "TRUE", getRangeValues: () => [["TRUE"]]};
  for (const formula of ['AND(REFTEXT())', 'AND(nm)', 'LET(x,A1,AND(x))']) {
    expect(evaluate(parse(tokenize(formula), {functionRegistry}), ctx)).toMatchObject({type: ErrorType.VALUE});
  }
  expect(evaluate(parse(tokenize('AND(A1&"")'), {functionRegistry}), ctx)).toBe(true);
});
