import {captureEvaluationClock} from "@msheet/core/temporal";
import {resolveValueConversion} from "@msheet/formula/coercion";
import {expect, it} from "vitest";
import type {Worksheet, ConditionalFormatCondition} from "@msheet/core/types";
import {numberBackend} from "@msheet/core/numeric";
import {getConditionalFormatPatch, normalizeConditionalFormatRule} from "../index";

it.each([
 [1E20, {type: "formula", formula: '=A1&""="1E+20"'}],
 [1E-7, {type: "text", operator: "equalTo", value: {kind: "formula", formula: "=B1"}}],
 [1E20, {type: "text", operator: "contains", value: "E+"}],
 [1E-7, {type: "text", operator: "beginsWith", value: "0.000"}],
 [1E20, {type: "text", operator: "endsWith", value: "E+20"}],
] satisfies [number, ConditionalFormatCondition][])("matches Excel numeric text on cell and operand sides: %s %j", (value, condition) => {
 const rule = normalizeConditionalFormatRule({id: "r", ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}],
   condition, format: {bold: true}}, 0);
 expect(rule).not.toBeNull();
 if (!rule) throw Error("Expected rule");
 for (const cellValue of [numberBackend.fromNumber(value)]) {
   const sheet: Worksheet = {id: "s", name: "Sheet1", cells: {
     "0,0": {input: "", value: cellValue}, "0,1": {input: "", value: numberBackend.fromNumber(value)}},
     borderEdges: {}, merges: {}, columnWidths: {}, rowHeights: {}, conditionalFormats: [rule]};
   expect(sheet.conditionalFormats).toHaveLength(1);
   expect(getConditionalFormatPatch(sheet, {row: 0, col: 0}, {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend)})).toEqual({bold: true});
 }
});
