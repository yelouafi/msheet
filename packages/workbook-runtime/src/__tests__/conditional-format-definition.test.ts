import { expect, it } from "vitest";
import type { ConditionalFormatCondition, ConditionalFormatRule } from "@msheet/core/types";
import { prepareConditionalFormatDefinition, type ConditionalFormatDefinition } from "../features/conditional-format-definition";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
import { createFormulaEnvironment } from "../formula-environment";

const registry = createFormulaEnvironment([]), identity = {id: "rule-1", priority: 0}, grid = {rows: 10, cols: 10};
const input = (): Omit<ConditionalFormatRule, "id" | "priority"> => ({ranges: [{start: {row: 2, col: 1}, end: {row: 0, col: 0}}],
  condition: {type: "formula", formula: "A1>0"}, format: {bold: true}});
const prepare = (value: ConditionalFormatDefinition) => prepareConditionalFormatDefinition(value, identity, grid, registry,
  createCalculationBudget(resolveCalculationLimits()));

it("owns normalized coverage and pins a stable formula anchor", () => {
  const source = input(), result = prepare(source);
  expect(result.ranges).toEqual([{start: {row: 0, col: 0}, end: {row: 2, col: 1}}]);
  expect(result.formulaAnchor).toEqual({row: 0, col: 0});
  expect(result.condition).toEqual({type: "formula", formula: "=A1>0"});
  source.ranges[0].start.row = 9; source.format.bold = false;
  expect(result.format.bold).toBe(true);
  expect(result.ranges[0].end.row).toBe(2);
  expect(Object.isFrozen(result.condition)).toBe(true);
});

it.each<ConditionalFormatCondition>([
  {type: "cellValue", operator: "between", value: 1, value2: 3},
  {type: "text", operator: "contains", value: "abc"},
  {type: "blank", operator: "blank"}, {type: "error", operator: "error"},
  {type: "duplicateValues", operator: "duplicate"},
  {type: "rankedValues", direction: "top", mode: "count", value: 3},
  {type: "averageValues", operator: "aboveAverage"},
  {type: "date", operator: "today"},
  {type: "colorScale", minColor: "#ff0000", maxColor: "#0000ff"},
  {type: "dataBar", color: "#0000ff"},
  {type: "iconSet", iconSet: "3Arrows", thresholds: [{type: "percent", value: 33}, {type: "percent", value: 67}]},
])("normalizes supported condition $type", condition => {
  expect(prepare({...input(), condition}).condition.type).toBe(condition.type);
});

it.each([
  {ranges: []}, {ranges: [{start: {row: -1, col: 0}, end: {row: 1, col: 0}}]},
  {ranges: [{start: {row: 0, col: 0}, end: {row: 10, col: 0}}]},
  {ranges: [{start: {row: 0, col: 0}, end: {row: 1, col: 0}, sheet: "Other"}]},
  {formulaAnchor: {row: 0.5, col: 0}}, {stopIfTrue: "yes"},
  {scope: {kind: "unknown"}}, {condition: {type: "unknown"}},
  {condition: {type: "formula", formula: "=1+"}}, {id: "caller-id"},
])("rejects invalid authored definition %j", patch => {
  expect(() => prepare({...input(), ...patch} as unknown as ConditionalFormatDefinition)).toThrow(TypeError);
});

it("reserves definition storage before normalization", () => {
  expect(() => prepareConditionalFormatDefinition(input(), identity, grid, registry,
    createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 1})))).toThrow("maxMaterializedCells");
});

it("retains a semantic Pivot target with empty current coverage", () => {
  const result = prepare({...input(), ranges: [], scope: {kind: "pivotTableValues", pivotTableId: "pivot-1", measureId: "measure-1"}});
  expect(result.ranges).toEqual([]);
  expect(result.scope).toEqual({kind: "pivotTableValues", pivotTableId: "pivot-1", measureId: "measure-1"});
  expect(result.formulaAnchor).toBeUndefined();
});
