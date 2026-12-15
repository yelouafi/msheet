import {captureEvaluationClock} from "@msheet/core/temporal";
import {resolveValueConversion} from "../../coercion";
import {expect, it} from "vitest";
import {numberBackend} from "@msheet/core/numeric";
import {ErrorType, SpreadsheetError} from "@msheet/core/errors";
import type {CellValue} from "@msheet/core/types";
import type {EvalContext} from "../../eval-context";
import {compileScalarInstructions, evaluate, evaluateScalarInstructions, type ScalarInstruction} from "../../evaluator";
import {parse} from "../../parser";
import {tokenize} from "../../tokenizer";
import {comparisonEqualityCases, createFormulaPackAuditRunner} from "../../test-utils";

const runAuditCase = createFormulaPackAuditRunner([]);
const locales = [{locale: "en-US", decimalSeparator: ".", thousandsSeparator: ",", text: "2.5"},
  {locale: "fr-FR", decimalSeparator: ",", thousandsSeparator: " ", text: "2,5"}];
for (const context of locales) {
  it.each([
    ['A1=2.5', false], ['"2,5"=2.5', false], ['"2.5"=2.5', false],
    ['A1<3', false], ['A1>3', true], ['1<"0"', true], ['"a"<TRUE', true], ['TRUE>1', true], ['"a">1', true],
    ['A1=A3', false], ['""=0', false], ['A6=0', false], ['FALSE=0', false], ['A7=FALSE', false], ['FALSE<0', false],
    ['A20=0', true], ['A20=""', true], ['A20<1', true], ['A20<"a"', true], ['A6=A20', true], ['""<0', false],
    ['"10"<"9"', true], ['"a"="A"', true], ['"B">"a"', true], ['"2,5">"10"', true],
    ['A20=FALSE', true], ['A20<TRUE', true], ['A20<"b"', true], ['"a">A20', true], ['TRUE=1', false],
  ] as const)(`${context.locale} Excel comparison %s`, (formula, expected) => runAuditCase({formula,
    cells: {"0,0": context.text, "2,0": 2.5, "5,0": "", "6,0": 0}, context, expected}));

  const orderingCases: readonly [CellValue | number, CellValue | number, readonly boolean[]][] = [
    [context.text, 3, [false, true, false, true, false, true]],
    [1, "0", [false, true, true, false, true, false]],
    ["a", true, [false, true, true, false, true, false]],
    [true, 1, [false, true, false, true, false, true]],
    [null, "a", [false, true, true, false, true, false]],
    [null, true, [false, true, true, false, true, false]],
    [null, "", [true, false, false, false, true, true]],
    [null, 0, [true, false, false, false, true, true]],
    [2.5, {kind: "number", value: 2.5}, [true, false, false, false, true, true]],
  ];
  it.each(orderingCases)(`${context.locale} all comparison operators in AST and scalar executors: %j / %j`, (left, right, expected) => {
    const leftCell = typeof left === "number" ? numberBackend.fromNumber(left) : left;
    const rightCell = typeof right === "number" ? numberBackend.fromNumber(right) : right;
    const ctx: EvalContext = {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion(context, numberBackend), ...context, numeric: numberBackend, currentSheet: "S",
      getCellValue: (_sheet, _row, col) => col === 0 ? leftCell : rightCell,
      getRangeValues: () => [[leftCell, rightCell]]};
    const parameters = {numbers: [0, 0, 0, 1], texts: [], numberStart: 0, textStart: 0};
    const results = ["=", "<>", "<", ">", "<=", ">="].map(op => {
      const plan: ScalarInstruction = {type: "binaryOp", op,
        left: {type: "cellRef", row: 0, col: 1, sheet: undefined},
        right: {type: "cellRef", row: 2, col: 3, sheet: undefined}};
      const ast = evaluate(parse(tokenize(`A1${op}B1`)), ctx);
      expect(evaluateScalarInstructions(plan, parameters, ctx)).toBe(ast);
      expect(compileScalarInstructions(plan)(parameters, ctx)).toBe(ast);
      return ast;
    });
    expect(results).toEqual(expected);
  });
  it.each(comparisonEqualityCases)(`${context.locale} shared scalar equality %j / %j`, (left, right, expected) =>
    runAuditCase({formula: 'A1=B1', grid: [[left, right]], context, expected}));

  for (const executor of ["AST", "scalar instructions", "compiled instructions"] as const) {
    it.each([
      ["=", 2.5, [false, true, false]],
      ["<", 2.5, [false, false, false]],
      [">", 2.5, [true, false, true]],
      ["=", context.text, [true, false, false]],
      ["<", context.text, [false, true, false]],
      [">", context.text, [false, false, true]],
      ["=", true, [false, false, true]],
      ["<", true, [true, true, false]],
      [">", true, [false, false, false]],
    ] as const)(`${context.locale} lifted range comparison in ${executor}: A1:A4 %s %j`, (op, operand, expected) => {
      const error = new SpreadsheetError(ErrorType.NA);
      const right = typeof operand === "number" ? numberBackend.fromNumber(operand) : operand;
      const grid: CellValue[][] = [[context.text, right], [numberBackend.fromNumber(2.5)], [true], [error]];
      const ctx: EvalContext = {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion(context, numberBackend),
        ...context, numeric: numberBackend, currentSheet: "S",
        getCellValue: (_sheet, row, col) => grid[row]?.[col] ?? null,
        getRangeValues: (_sheet, startRow, startCol, endRow, endCol) =>
          grid.slice(startRow, endRow + 1).map(row => row.slice(startCol, endCol + 1)),
      };
      const plan: ScalarInstruction = {
        type: "binaryOp", op,
        left: {
          type: "range",
          start: {row: 0, col: 1, sheet: undefined},
          end: {row: 2, col: 3, sheet: undefined},
        },
        right: {type: "cellRef", row: 4, col: 5, sheet: undefined},
      };
      const parameters = {numbers: [0, 0, 3, 0, 0, 1], texts: [], numberStart: 0, textStart: 0};
      const result = executor === "AST" ? evaluate(parse(tokenize(`A1:A4${op}B1`)), ctx)
        : executor === "scalar instructions" ? evaluateScalarInstructions(plan, parameters, ctx)
        : compileScalarInstructions(plan)(parameters, ctx);
      expect(result).toEqual({
        kind: "array", height: 4, width: 1,
        values: [[expected[0]], [expected[1]], [expected[2]], [error]],
      });
    });
  }
}
it("keeps numeric objects numeric and propagates each lifted error, while @ selects the first element", () => {
  const error = new SpreadsheetError(ErrorType.NA);
  const ctx: EvalContext = {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), numeric: numberBackend, currentSheet: "S", getCellValue: () => null,
    getRangeValues: () => []};
  expect(evaluate(parse(tokenize('@{1,#N/A}=1')), ctx)).toBe(true);
  expect(evaluate(parse(tokenize('{1,#N/A}=1')), ctx)).toEqual({kind: "array", height: 1, width: 2, values: [[true, error]]});
  expect(evaluate(parse(tokenize('1={1,#N/A}')), ctx)).toEqual({kind: "array", height: 1, width: 2, values: [[true, error]]});
});
