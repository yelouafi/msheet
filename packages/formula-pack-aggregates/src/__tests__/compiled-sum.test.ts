import {expect, it} from "vitest";
import {ErrorType, SpreadsheetError} from "@msheet/core/errors";
import {numberBackend} from "@msheet/core/numeric";
import type {CellValue} from "@msheet/core/types";
import type {ASTNode} from "@msheet/formula/ast";
import type {EvalContext} from "@msheet/formula/eval-context";
import {FORMULA_FUNCTION_PACK} from "../index";

const sum = FORMULA_FUNCTION_PACK.functions?.find(definition => definition.id === "sum");
if (!sum?.compiledCall?.acceptsRangeArguments || !sum.compiledCall.rangeOnly) throw Error("Missing direct-range SUM capability");

it("keeps referenced coercion and defers overflow until after later errors", () => {
  const range: ASTNode = {type: "range", start: {row: 0, col: 0}, end: {row: 3, col: 0}, span: {start: 0, end: 5}};
  const values: CellValue[] = [numberBackend.fromNumber(1e308), numberBackend.fromNumber(1e308),
    "ignored", new SpreadsheetError(ErrorType.DIV0)];
  const events: string[] = [];
  const ctx: EvalContext = {currentSheet: "S", numeric: numberBackend,
    getCellValue: () => null,
    getRangeValues: () => {events.push("read-all"); return values.map(value => [value]);}};
  const expected = sum.impl([range], ctx, () => {throw Error("SUM must resolve a direct range itself");});
  const actual = sum.compiledCall.execute([{omitted: false,
    evaluate: () => {throw Error("SUM must visit a direct range");},
    visitRange: visit => {events.push("visit-range"); values.forEach(visit);}}], ctx);
  expect(actual).toEqual(expected);
  expect(actual).toMatchObject({type: ErrorType.DIV0});
  expect(events).toEqual(["read-all", "visit-range"]);
});

it("uses row-major referenced values, ignores text and booleans, and stops after the first error range", () => {
  const range: ASTNode = {type: "range", start: {row: 0, col: 0}, end: {row: 1, col: 1}, span: {start: 0, end: 5}};
  const values: CellValue[][] = [[numberBackend.fromNumber(2), "12"], [true, numberBackend.fromNumber(3)]];
  const ctx: EvalContext = {currentSheet: "S", numeric: numberBackend,
    getCellValue: () => null, getRangeValues: () => values};
  const expected = sum.impl([range], ctx, () => {throw Error("Unexpected evaluation");});
  const actual = sum.compiledCall.execute([{omitted: false,
    evaluate: () => {throw Error("Unexpected evaluation");},
    visitRange: visit => {for (const row of values) for (const value of row) visit(value);}}], ctx);
  expect(actual).toEqual(expected);
  expect(actual).toEqual(numberBackend.fromNumber(5));
  const error = new SpreadsheetError(ErrorType.REF);
  let laterVisits = 0;
  expect(sum.compiledCall.execute([{omitted: false, evaluate: () => null,
    visitRange: visit => {visit(error); visit(numberBackend.fromNumber(10));}},
  {omitted: false, evaluate: () => null, visitRange: () => {laterVisits++;}}], ctx)).toEqual(error);
  expect(laterVisits).toBe(0);
});
