import {captureEvaluationClock} from "@msheet/core/temporal";
import {resolveValueConversion} from "../../coercion";
import {expect, it} from "vitest";
import {numberBackend, createOwnedNumericBackend, formatNumericForDisplay} from "@msheet/core/numeric";
import type {CellValue} from "@msheet/core/types";
import {materializeFormulaResult} from "../../reference-value";
import type {EvalContext} from "../../eval-context";
import {evaluate, compileScalarInstructions, evaluateScalarInstructions, type ScalarInstruction} from "../../evaluator";
import {parse} from "../../parser";
import {tokenize} from "../../tokenizer";
import {coerceScalarToText} from "../../coercion";

// Excel 16.114.1 loc/loc2/loc3/loc13/loc14/loc15 generated probes, 2026-11-04.
// Decimal separators normalized to dot. The sign does not count toward 20 characters.
const probes = [
  ["2360.87", "2360.87", "2360,87"],
  ["2.5", "2.5", "2,5"],
  ["1500000000000000", "1500000000000000", "1500000000000000"],
  ["1E+20", "1E+20", "1E+20"],
  ["(0.1+0.2)", "0.3", "0,3"],
  ["TRUE", "TRUE", "TRUE"],
  ["-1234567.891", "-1234567.891", "-1234567,891"],
  ["(1/3)", "0.333333333333333", "0,333333333333333"],
  ["1E-7", "0.0000001", "0,0000001"],
  ["44926", "44926", "44926"],
  ["FALSE", "FALSE", "FALSE"],
  ["1000000000000000", "1000000000000000", "1000000000000000"],
  ["10000000000000000000", "10000000000000000000", "10000000000000000000"],
  ["100000000000000000000", "1E+20", "1E+20"],
  ["123456789012345000", "123456789012345000", "123456789012345000"],
  ["99999999999999900000", "99999999999999900000", "99999999999999900000"],
  ["1E+21", "1E+21", "1E+21"],
  ["0.00001", "0.00001", "0,00001"],
  ["0.000000001", "0.000000001", "0,000000001"],
  ["0.000000000123", "0.000000000123", "0,000000000123"],
  ["0.000000000123456789", "0.000000000123456789", "0,000000000123456789"],
  ["1234567.12345678", "1234567.12345678", "1234567,12345678"],
  ["-1E-20", "-1E-20", "-1E-20"],
  ["2^53", "9007199254740990", "9007199254740990"],
  ["0.1", "0.1", "0,1"],
  ["100", "100", "100"],
  ["1.5E+300", "1.5E+300", "1,5E+300"],
  ["(1/3*100000000000000000000)", "33333333333333300000", "33333333333333300000"],
  ["12345678901234.5", "12345678901234.5", "12345678901234,5"],
  ["0.00001234", "0.00001234", "0,00001234"],
  ["0.0000000001", "0.0000000001", "0,0000000001"],
  ["0.00000000001", "0.00000000001", "0,00000000001"],
  ["0.000000000001", "0.000000000001", "0,000000000001"],
  ["0.0000000000001", "0.0000000000001", "0,0000000000001"],
  ["0.00000000000001", "0.00000000000001", "0,00000000000001"],
  ["0.000000000000001", "0.000000000000001", "0,000000000000001"],
  ["0.0000000000000001", "0.0000000000000001", "0,0000000000000001"],
  ["0.00000000000000001", "0.00000000000000001", "0,00000000000000001"],
  ["0.000000000000000001", "0.000000000000000001", "0,000000000000000001"],
  ["0.0000000000000000001", "1E-19", "1E-19"],
  ["1.5E-19", "1.5E-19", "1,5E-19"],
  ["1.23456E-15", "1.23456E-15", "1,23456E-15"],
  ["-0.5", "-0.5", "-0,5"],
  ["100000000000000000000-1", "1E+20", "1E+20"],
  ["50000000000000000000", "50000000000000000000", "50000000000000000000"],
  ["-0.000000000000000001", "-0.000000000000000001", "-0,000000000000000001"],
  ["-99999999999999900000", "-99999999999999900000", "-99999999999999900000"],
  ["-0.000000000123456789", "-0.000000000123456789", "-0,000000000123456789"],
  ["-10000000000000000000", "-10000000000000000000", "-10000000000000000000"],
  ["0.0000000000000000012", "1.2E-18", "1,2E-18"],
  ["12000000000000000000", "12000000000000000000", "12000000000000000000"],
  ["123456789012345", "123456789012345", "123456789012345"],
  ["0.123456789012345", "0.123456789012345", "0,123456789012345"],
  ["0", "0", "0"],
  ["1E+100", "1E+100", "1E+100"],
  ["1.23456789012345E-100", "1.2345678901235E-100", "1,2345678901235E-100"],
  ["1.23456789012345E+25", "1.23456789012345E+25", "1,23456789012345E+25"],
  ["1.23456789012345E+100", "1.2345678901235E+100", "1,2345678901235E+100"],
  ["-1.23456789012345E+25", "-1.23456789012345E+25", "-1,23456789012345E+25"],
  ["-1.23456789012345E+100", "-1.2345678901235E+100", "-1,2345678901235E+100"],
  ["1.23456789012345E-25", "1.23456789012345E-25", "1,23456789012345E-25"],
  ["1.23456789012345E+300", "1.2345678901235E+300", "1,2345678901235E+300"],
  ["9.99999999999999E+99", "1E+100", "1E+100"],
  // Excel 16.114.1 loc17: negative exponent boundary, 2026-11-04.
  ["9.99999999999999E-100", "1E-99", "1E-99"],
  ["9.99999999999995E-100", "1E-99", "1E-99"],
  ["1.99999999999999E+100", "2E+100", "2E+100"],
  ["0.0000123456789012345", "1.23456789012345E-05", "1,23456789012345E-05"],
  ["(2/3)", "0.666666666666667", "0,666666666666667"],
  ["1.23456789012344E+100", "1.2345678901234E+100", "1,2345678901234E+100"],
  ["1/30000", "3.33333333333333E-05", "3,33333333333333E-05"],
  ["2/3", "0.666666666666667", "0,666666666666667"],
  ["-0", "0", "0"],
  ["1.2E+20", "1.2E+20", "1,2E+20"],
  ["1.23456789012345E+99", "1.23456789012345E+99", "1,23456789012345E+99"]
] as const;
const ctx: EvalContext = {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale: "en-US",decimalSeparator: ".",thousandsSeparator: ","}, numberBackend), numeric: numberBackend, currentSheet: "S",
    getCellValue: () => null, getRangeValues: () => []};
const evalText = (source: string) => evaluate(parse(tokenize(source)), ctx);
const plan: ScalarInstruction = {type: "binaryOp", op: "&",
  left: {type: "cellRef", row: 0, col: 1, sheet: undefined}, right: {type: "string", value: 0}};
const parameters = {numbers: [0, 0], texts: [""], numberStart: 0, textStart: 0};

it.each(probes)("Excel number text %s rounds to 15 digits, plain within 20 characters, otherwise scientific: %s", (source, expected, commaExpected) => {
  expect(evalText(`(${source})&""`)).toBe(expected);
  const value = materializeFormulaResult(evalText(source));
  const context: EvalContext = {...ctx, getCellValue: () => value};
  expect(evaluateScalarInstructions(plan, parameters, context)).toBe(expected);
  expect(compileScalarInstructions(plan)(parameters, context)).toBe(expected);
  const commaContext = {...context, conversion: resolveValueConversion({locale:"fr-FR", decimalSeparator:",", thousandsSeparator:"."}, numberBackend)};
  expect(evaluate(parse(tokenize(`(${source})&""`)), commaContext)).toBe(commaExpected);
  expect(evaluateScalarInstructions(plan, parameters, commaContext)).toBe(commaExpected);
  expect(compileScalarInstructions(plan)(parameters, commaContext)).toBe(commaExpected);
});

it("normalizes native and backend signed zero and keeps canonical and General display output", () => {
  const owned = createOwnedNumericBackend(numberBackend);
  expect(coerceScalarToText(-0 as unknown as CellValue, {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, owned)})).toBe("0");
  expect(coerceScalarToText(owned.fromNumber(-0), {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, owned)})).toBe("0");
  expect(coerceScalarToText(1E20 as unknown as CellValue, {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, owned)})).toBe("1E+20");
  expect(owned.toCanonicalString(owned.fromNumber(1E20))).toBe("1e20");
  expect(owned.toCanonicalString(owned.fromNumber(1E-7))).toBe("1e-7");
  expect(formatNumericForDisplay(numberBackend.fromNumber(1E20))).toBe("1e20");
  expect(formatNumericForDisplay(numberBackend.fromNumber(1E-7))).toBe("1e-7");
});

it("concatenates every array element with pinned shape and unchanged booleans/errors", () => {
  expect(evalText('{1E20,1E-7;-1E-18,1.2E-18}&""')).toEqual({kind: "array", height: 2, width: 2,
    values: [["1E+20", "0.0000001"], ["-0.000000000000000001", "1.2E-18"]]});
  expect(evalText('1/0&""')).toMatchObject({type: "#DIV/0!"});
});

it("uses the same conversion in compiled range concatenation and right-hand numeric operands", () => {
 const values = [[numberBackend.fromNumber(1E20)], [numberBackend.fromNumber(1E-7)]];
 const ctxArray: EvalContext = {...ctx, getCellValue: (_s, row) => values[row]?.[0] ?? null, getRangeValues: () => values};
 const rangePlan: ScalarInstruction = {type: "binaryOp", op: "&", left: {type: "range",
  start: {row: 0, col: 1, sheet: undefined}, end: {row: 2, col: 3, sheet: undefined}}, right: {type: "string", value: 0}};
 const rangeParameters = {...parameters, numbers: [0,0,1,0]};
 const expected = {kind: "array", height: 2, width: 1, values: [["1E+20"], ["0.0000001"]]};
 expect(evaluateScalarInstructions(rangePlan, rangeParameters, ctxArray)).toEqual(expected);
 expect(compileScalarInstructions(rangePlan)(rangeParameters, ctxArray)).toEqual(expected);
 expect(evalText('"x"&1500000000000000')).toBe("x1500000000000000");
 const rightPlan: ScalarInstruction = {type: "binaryOp", op: "&", left: {type: "string", value: 0},
  right: {type: "cellRef", row: 0, col: 1, sheet: undefined}};
 const rightContext: EvalContext = {...ctx, getCellValue: () => numberBackend.fromNumber(1500000000000000)};
 expect(compileScalarInstructions(rightPlan)({...parameters, texts: ["x"]}, rightContext)).toBe("x1500000000000000");
});

it("rounds the 15-digit decimal string half-up to the scientific budget with exponent carry", () => {
 expect(coerceScalarToText(numberBackend.fromNumber(1.234567890123449E100), {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend)})).toBe("1.2345678901235E+100");
 expect(coerceScalarToText(numberBackend.fromNumber(-1.234567890123449E100), {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend)})).toBe("-1.2345678901235E+100");
 expect(coerceScalarToText(numberBackend.fromNumber(9.99999999999995E-100), {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend)})).toBe("1E-99");
 expect(coerceScalarToText(numberBackend.fromNumber(-9.99999999999995E-100), {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend)})).toBe("-1E-99");
});

it("keeps formula number text within 20 characters without its sign across decades -330 to 308", () => {
  const outputs: string[] = [];
  for (let exponent = -330; exponent <= 308; exponent++) {
    for (const mantissa of ["1", "1.23456789012345", "9.99999999999995", "9.99999999999999"]) {
      const value = Number(`${mantissa}e${exponent}`);
      if (!Number.isFinite(value)) continue;
      for (const sign of [1, -1]) {
        outputs.push(coerceScalarToText(numberBackend.fromNumber(sign * value), {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend)}).replace(/^-/, ""));
      }
    }
  }
  expect(outputs).toHaveLength(5108);
  expect(outputs.filter(output => output.length > 20)).toEqual([]);
});
