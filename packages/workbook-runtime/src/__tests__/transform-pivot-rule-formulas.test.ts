import { expect, it } from "vitest";
import type { ConditionalFormatCondition } from "@msheet/core/types";
import { transformPivotRuleFormulas } from "../features/transform-pivot-rule-formulas";
import { updatePivotRuleFormulas } from "../features/update-pivot-rule-formulas";
import { readPivotFormulaProgram, readPivotThresholdFormulaProgram } from "../features/pivot-formula-program";
import { AxisSplice } from "../internal/axis-splice";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const scope = {kind: "pivotTableValues" as const, pivotTableId: "report", measureId: "sum"};
const original = {scope, sheetId: "old", sheetName: "Old", anchor: {row: 0, col: 0}};
const condition: ConditionalFormatCondition = {type: "dataBar", color: "#4285f4",
  min: {type: "formula", value: {kind: "formula", formula: "=B2"}},
  max: {type: "formula", value: {kind: "formula", formula: "=Old!$A$1"}}};
const initial = () => updatePivotRuleFormulas(undefined, {definition: {scope, condition, formulaAnchor: {row: 1, col: 1}}, placement: original}, budget());
it("composes structural edits, rename, report movement and old-host deletion across every operand", () => {
  const input = initial(), before = JSON.stringify(input);
  const shifted = {...original, anchor: {row: 2, col: 0}};
  let formulas = transformPivotRuleFormulas(input, condition, original, shifted,
    {kind: "structural", target: {id: "old", name: "Old"}, axis: "row", splice: new AxisSplice("insert", 10, 0, 2)}, budget());
  const renamed = {...shifted, sheetName: "Renamed"};
  formulas = transformPivotRuleFormulas(formulas, condition, shifted, renamed,
    {kind: "references", transform: {kind: "renameSheet", sheetId: "old", oldName: "Old", newName: "Renamed"}}, budget());
  const moved = {...original, sheetId: "new", sheetName: "New", anchor: {row: 4, col: 3}};
  formulas = transformPivotRuleFormulas(formulas, condition, renamed, moved, {kind: "moveReport"}, budget());
  formulas = transformPivotRuleFormulas(formulas, condition, moved, moved,
    {kind: "references", transform: {kind: "deleteSheet", sheetId: "old", sheetName: "Renamed"}}, budget());
  expect(formulas.slots.map(slot => slot.formula)).toEqual(["=B2", "=Old!$A$1"]);
  expect(formulas.slots.map(slot => readPivotFormulaProgram(slot.program, {row: 1, col: 1}, budget()).formula)).toEqual(["=E6", "=#REF!"]);
  expect(formulas.slots.map(slot => readPivotThresholdFormulaProgram(slot.program, budget()).formula)).toEqual(["=B4", "=#REF!"]);
  expect(JSON.stringify(input)).toBe(before);
});
it("rejects inconsistent final placement and semantic owner replacement", () => {
  const input = initial();
  expect(() => transformPivotRuleFormulas(input, condition, original, original,
    {kind: "structural", target: {id: "old", name: "Old"}, axis: "row", splice: new AxisSplice("insert", 10, 0, 2)}, budget())).toThrow("placement");
  expect(() => transformPivotRuleFormulas(input, condition, original, {...original, scope: {...scope, measureId: "count"}}, {kind: "moveReport"}, budget())).toThrow("semantic scope");
  expect(() => transformPivotRuleFormulas(input, condition, original, original,
    {kind: "references", transform: {kind: "deleteSheet", sheetId: "old", sheetName: "Old"}}, budget())).toThrow("deleted host");
});
it("preserves the input on resource rejection and validates all prior slots", () => {
  const input = initial(), before = JSON.stringify(input);
  expect(() => transformPivotRuleFormulas(input, condition, original, original, {kind: "moveReport"},
    createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 1})))).toThrow("maxMaterializedCells");
  expect(JSON.stringify(input)).toBe(before);
  expect(() => transformPivotRuleFormulas({...input, slots: input.slots.slice(1)}, condition, original, original, {kind: "moveReport"}, budget())).toThrow("Missing");
  expect(transformPivotRuleFormulas(input, condition, original, original, {kind: "moveReport"}, budget())).toEqual(input);
});


it("moves references in every Pivot operand while retaining labels, scope and placement", () => {
  const input = initial(), before = JSON.stringify(input);
  const change = {kind: "rangeMove" as const, transform: {kind: "move" as const, relocate: false as const,
    sourceRange: {start: {row: 0, col: 0}, end: {row: 1, col: 1}}, targetStart: {row: 5, col: 3},
    nameScope: {sourceSheetId: "old", sourceSheetName: "Old", targetSheetId: "data", targetSheetName: "Data",
      sourceLocalNames: [], unresolvedSourceNames: [], shadowedWorkbookNames: [], workbookQualifier: null}}};
  const moved = transformPivotRuleFormulas(input, condition, original, original, change, budget());
  expect(moved.scope).toEqual(scope);
  expect(moved.slots.map(slot => slot.formula)).toEqual(["=B2", "=Old!$A$1"]);
  expect(moved.slots.map(slot => readPivotThresholdFormulaProgram(slot.program, budget()).formula)).toEqual(["=Data!E7", "=Data!$D$6"]);
  expect(moved.slots.map(slot => readPivotFormulaProgram(slot.program, {row: 2, col: 2}, budget()).formula)).toEqual(["=C3", "=Data!$D$6"]);
  const restored = transformPivotRuleFormulas(JSON.parse(JSON.stringify(moved)), condition, original, original, {kind: "moveReport"}, budget());
  expect(restored).toEqual(moved);
  expect(() => transformPivotRuleFormulas(input, condition, original, {...original, anchor: {row: 1, col: 0}}, change, budget())).toThrow("placement");
  expect(() => transformPivotRuleFormulas(input, condition, original, original, change,
    createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 1})))).toThrow("maxMaterializedCells");
  expect(JSON.stringify(input)).toBe(before);
});
