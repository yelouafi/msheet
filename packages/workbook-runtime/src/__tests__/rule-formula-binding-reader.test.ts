import {captureEvaluationClock} from "@msheet/core/temporal";
import {resolveValueConversion} from "@msheet/formula/coercion";
import {numberBackend} from "@msheet/core/numeric";
import { expect, it } from "vitest";
import { getConditionalFormatPatch } from "@msheet/conditional-formatting";
import type { Worksheet } from "@msheet/core/types";
import { createRuleFormulaBindingReader } from "../features/rule-formula-binding-reader";
import { prepareStructuralFormulaBindings } from "../features/structural-formula-bindings";
import { decodeDocumentFormulaBindings } from "../features/document-formula-binding";
import { AxisSplice } from "../internal/axis-splice";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const host = {id: "s", name: "Data"};
const coverage = [{start: {row: 0, col: 0}, end: {row: 15, col: 0}}];
function entry() {
  const programs = prepareStructuralFormulaBindings({formula: "=A6>3", anchor: {row: 0, col: 0}, host, target: host},
    [{start: {row: 0, col: 0}, end: {row: 14, col: 0}}], "row", new AxisSplice("insert", 20, 5, 1), budget());
  return {sheetId: "s", ruleId: "r", formula: "=A6>3", bindings: decodeDocumentFormulaBindings(JSON.parse(JSON.stringify(programs)),
    "s", coverage, {rows: 21, cols: 10}, budget())};
}

it("feeds loaded rule programs to conditional formatting without splitting rule identity", () => {
  const input = entry(), reader = createRuleFormulaBindingReader([input], budget());
  const sheet: Worksheet = {id: "s", name: "Data", cells: {}, borderEdges: {}, merges: {}, columnWidths: {}, rowHeights: {},
    conditionalFormats: [{id: "r", priority: 0, ranges: coverage, formulaAnchor: {row: 0, col: 0},
      condition: {type: "formula", formula: input.formula}, format: {bold: true}}]};
  for (const row of [0, 5, 11]) expect(getConditionalFormatPatch(sheet, {row, col: 0}, {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend),
    resolveFormula: reader.resolve,
    getCellData: (_id, sourceRow) => ({input: "", value: {kind: "number", value: [6, 11, 16].includes(sourceRow) ? 8 : 0}}),
  })).toMatchObject({bold: true});
  expect(sheet.conditionalFormats).toHaveLength(1);
});

it("owns its entries and rejects duplicate, missing and ambiguous bindings", () => {
  const input = JSON.parse(JSON.stringify(entry())), reader = createRuleFormulaBindingReader([input], budget());
  input.bindings[0].basis.formula = "=0";
  const owner = {sheetId: "s", ruleId: "r", formula: "=A6>3", cell: {row: 0, col: 0}};
  expect(reader.resolve(owner)).toBe("=A7>3");
  expect(reader.resolve({...owner, ruleId: "other"})).toBeUndefined();
  expect(() => reader.resolve({...owner, cell: {row: 20, col: 0}})).toThrow("Missing");
  expect(() => createRuleFormulaBindingReader([entry(), entry()], budget())).toThrow("Duplicate");
  const duplicate = entry(); duplicate.bindings = [...duplicate.bindings, duplicate.bindings[0]];
  expect(() => createRuleFormulaBindingReader([duplicate], budget()).resolve(owner)).toThrow("Ambiguous");
});
