import {expect, it} from "vitest";
import {movePivotConditionalFormatRule} from "../features/move-pivot-conditional-format-rule";
import {createPivotRuleFormulaReader} from "../features/pivot-rule-formula-reader";
import {ownData} from "../internal/owned-data";
import type {AuthoredConditionalFormatRule} from "../model/workbook";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const scope = {kind: "pivotTableValues" as const, pivotTableId: "pivot", measureId: "sum"};
const result = {report: {id: "pivot", sheetId: "r", sheetName: "Report", anchor: {row: 0, col: 0}, measureIds: ["sum"],
  cells: [{offset: {row: 0, col: 0}, coordinates: {measureId: "sum"}}]}, grid: {rows: 30, cols: 30}};
const move = {kind: "move" as const, relocate: false as const, sourceRange: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, targetStart: {row: 5, col: 2},
  nameScope: {sourceSheetId: "s", sourceSheetName: "Source", targetSheetId: "t", targetSheetName: "Target",
    sourceLocalNames: [], unresolvedSourceNames: [], shadowedWorkbookNames: [], workbookQualifier: null}};
const rule = (formula = "=Source!A1") => ownData<AuthoredConditionalFormatRule>({id: "rule", priority: 4, scope, ranges: [],
  condition: {type: "formula", formula}, format: {bold: true}});
it("captures empty scoped owners and projects referenced cells without relocating the report", () => {
  const input = rule(), moved = movePivotConditionalFormatRule(input, {...result, report: {...result.report, cells: []}}, move, budget());
  expect(moved).toMatchObject({id: input.id, priority: 4, scope, ranges: [], condition: {type: "formula", formula: "=Target!C6"}, formulaAnchor: {row: 0, col: 0}});
  const reader = createPivotRuleFormulaReader({...result, scope, condition: moved.condition, formulas: moved.pivotFormulas!}, budget());
  expect(reader.resolve("=Target!C6", {row: 0, col: 0})).toBe("=Target!C6");
  expect(input.pivotFormulas).toBeUndefined();
});
it("preflights current instances and retains earlier history on a subsequent move", () => {
  const first = movePivotConditionalFormatRule(rule(), result, move, budget());
  const secondMove = {...move, sourceRange: {start: {row: 5, col: 2}, end: {row: 6, col: 2}}, targetStart: {row: 9, col: 4},
    nameScope: {...move.nameScope, sourceSheetId: "t", sourceSheetName: "Target", targetSheetId: "s", targetSheetName: "Source"}};
  const second = movePivotConditionalFormatRule(JSON.parse(JSON.stringify(first)), result, secondMove, budget());
  expect(second.condition).toEqual({type: "formula", formula: "=Source!E10"});
  expect(createPivotRuleFormulaReader({...result, scope, condition: second.condition, formulas: second.pivotFormulas!}, budget())
    .resolve("=Source!E10", {row: 0, col: 0})).toBe("=Source!E10");
  expect(second.pivotFormulas!.slots[0].program.transforms).toHaveLength(2);
  expect(() => movePivotConditionalFormatRule(rule("=SUM(Source!A1:A3)"), result, move, budget())).toThrow("partially");
  expect(first.pivotFormulas!.slots[0].program.transforms).toHaveLength(1);
});
it("retains formula-free rules and rejects foreign owners or exhausted work", () => {
  const input = ownData({...rule(), condition: {type: "cellValue" as const, operator: "greaterThan" as const, value: 1}});
  expect(movePivotConditionalFormatRule(input, result, move, budget())).toBe(input);
  expect(() => movePivotConditionalFormatRule(input, {...result, report: {...result.report, id: "foreign"}}, move, budget())).toThrow("owner");
  expect(() => movePivotConditionalFormatRule(rule(), result, move,
    createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 1})))).toThrow("maxMaterializedCells");
});
