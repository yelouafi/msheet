import {captureEvaluationClock} from "@msheet/core/temporal";
import {numberBackend} from "@msheet/core/numeric";
import {resolveValueConversion} from "@msheet/formula/coercion";
import {expect, it} from "vitest";
import type {Worksheet} from "@msheet/core/types";
import {createFormulaFunctionRegistry} from "@msheet/formula/function-registry";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {getConditionalFormatPatch, normalizeConditionalFormatRule} from "../index";

it.each([
  ['="FALSE"', {bold: true}], ['="text"', {bold: true}], ['=""', undefined],
  ['=IF(A1,TRUE,FALSE)', undefined], ['=NOT(A1)', undefined],
] as const)("keeps final text conversion while formula logicals use Excel coercion: %s", (formula, expected) => {
  const functionRegistry = createFormulaFunctionRegistry(FORMULA_FUNCTION_PACKS);
  const rule = normalizeConditionalFormatRule({id: "r", ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}],
    condition: {type: "formula", formula}, format: {bold: true}}, 0, {functionRegistry});
  expect(rule).not.toBeNull();
  if (!rule) throw new Error("Expected rule");
  const sheet: Worksheet = {id: "s", name: "Sheet1", cells: {"0,0": {input: '=IF(FALSE,1,"")', value: ""}},
    borderEdges: {}, merges: {}, columnWidths: {}, rowHeights: {}, conditionalFormats: [rule]};
  expect(sheet.conditionalFormats).toHaveLength(1);
  expect(getConditionalFormatPatch(sheet, {row: 0, col: 0}, {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), functionRegistry})).toEqual(expected);
});
