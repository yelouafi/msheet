import {expect, it} from "vitest";
import {createFormulaFunctionRegistry} from "@msheet/formula-language";
import {copyRuleFormulaBindings} from "../features/copy-rule-formula-bindings";
import {decodeDocumentNameBindings} from "../features/document-name-bindings";
import {preflightMoveRuleBindings} from "../features/preflight-move-rule-bindings";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
import type {RuleFormulaBindingSlot, StructuralFormulaBinding} from "../model/rule-formula-binding";

const budget = () => createCalculationBudget(resolveCalculationLimits());
const host = {id: "sheet-1", name: "Sheet1"}, grid = {...host, rows: 10, cols: 10};
const range = {start: {row: 0, col: 0}, end: {row: 9, col: 9}};
const binding: StructuralFormulaBinding = {
  range, basis: {formula: "=A1", anchor: {row: 0, col: 0}, host, target: host},
  transforms: [{kind: "translate", axis: "row", sourceStart: 0, destinationStart: 0, deferred: true}],
};
const slots: RuleFormulaBindingSlot[] = [{formula: "=A1", bindings: [binding]}];

it("rejects a deferred translation followed by an ordinary step during copy", () => {
  const malformed: RuleFormulaBindingSlot[] = [{formula: "=A1", bindings: [{...binding, transforms: [
    ...binding.transforms,
    {kind: "translate", axis: "col", sourceStart: 0, destinationStart: 1},
    {kind: "translate", axis: "row", sourceStart: 0, destinationStart: 1, deferred: true},
  ]}]}];
  expect(() => copyRuleFormulaBindings(malformed, grid, grid,
    {topLeft: range.start, bottomRight: range.end}, {row: 0, col: 0}, budget()))
    .toThrow("Internal invariant: deferred formula translation must be a trailing step.");
  expect(malformed).toHaveLength(1);
  expect(malformed[0].bindings).toHaveLength(1);
  expect(malformed[0].bindings[0].transforms).toHaveLength(3);
});

it("rejects deferred translations in defined-name bindings", () => {
  expect(() => decodeDocumentNameBindings([{callerSheetId: host.id, bindings: [binding]}],
    {name: "Rate", sheetId: host.id, start: {row: 0, col: 0}, end: {row: 0, col: 0}, refersTo: "=A1"},
    {[host.id]: {name: host.name, gridRows: 10, gridCols: 10}}, budget()))
    .toThrow("Invalid deferred formula translation.");
});

it("rejects deferred translations in move preflight", () => {
  expect(() => preflightMoveRuleBindings(slots, createFormulaFunctionRegistry([], {includeDefaultPacks: false}), budget()))
    .toThrow("Invalid deferred formula translation.");
});
