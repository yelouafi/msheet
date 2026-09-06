import { expect, it } from "vitest";
import type { ConditionalFormatCondition, ConditionalFormatRule } from "@msheet/core/types";
import { prepareRowConditionalFormatPermutation } from "../features/row-conditional-format-permutation";
import { prepareFormulaRewrite } from "../features/sheet-references";
import { createEmptyWorkbook } from "../model/create-workbook";
import { ownData } from "../internal/owned-data";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";

const range = (row: number, end = row) => ({start: {row, col: 0}, end: {row: end, col: 0}});
const bounds = {topLeft: {row: 0, col: 0}, bottomRight: {row: 2, col: 0}};
const budget = () => createCalculationBudget(resolveCalculationLimits());
const rule = (condition: ConditionalFormatCondition): ConditionalFormatRule => ({id: "rule", priority: 7, stopIfTrue: true,
  ranges: [range(2)], condition, format: {bgColor: "#ff0000"}});

it("preserves all formula-bearing condition families and their original coordinate basis when coverage moves", () => {
  const formula = {kind: "formula" as const, formula: "=A1"};
  const conditions: ConditionalFormatCondition[] = [
    {type: "formula", formula: "=A1>0"},
    {type: "cellValue", operator: "between", value: formula, value2: formula},
    {type: "text", operator: "contains", value: formula},
    {type: "date", operator: "dateIs", value: formula},
    {type: "colorScale", minColor: "#000000", maxColor: "#ffffff", min: {type: "formula", value: formula}},
    {type: "dataBar", color: "#ff0000", max: {type: "formula", value: formula}},
    {type: "iconSet", iconSet: "3Arrows", thresholds: [{type: "formula", value: formula}, {type: "percent", value: 67}]},
  ];
  for (const condition of conditions) {
    const current = ownData([rule(condition)]);
    const moved = prepareRowConditionalFormatPermutation(current, bounds, [2, 1, 0], budget());
    expect(moved).toHaveLength(1);
    expect(moved[0]).toMatchObject({id: "rule", priority: 7, stopIfTrue: true, ranges: [range(0)], formulaAnchor: {row: 2, col: 0}});
    expect(moved[0].condition).toBe(current[0].condition);
    expect(moved[0].format).toBe(current[0].format);
    expect(current[0]).not.toHaveProperty("formulaAnchor");
    const restored = prepareRowConditionalFormatPermutation(moved, bounds, [2, 1, 0], budget());
    expect(restored[0]).toEqual({...current[0], formulaAnchor: {row: 2, col: 0}});
  }
});

it("keeps one statistical population across disjoint moved ranges and preserves Pivot scope", () => {
  const current = ownData([
    {...rule({type: "rankedValues", direction: "top", mode: "count", value: 2}), ranges: [range(0, 1)]},
    {...rule({type: "formula", formula: "=A1"}), id: "pivot", scope: {kind: "pivotTableValues" as const, pivotTableId: "p", measureId: "m"}},
  ]);
  const moved = prepareRowConditionalFormatPermutation(current, bounds, [0, 2, 1], budget());
  expect(moved).toHaveLength(2);
  expect(moved[0].ranges).toEqual([range(0), range(2)]);
  expect(moved[0].condition).toBe(current[0].condition);
  expect(moved[0]).not.toHaveProperty("formulaAnchor");
  expect(moved[1]).toBe(current[1]);
});

it("uses the retained formula anchor for later reference rewriting", () => {
  const initial = createEmptyWorkbook();
  const conditionalFormats = prepareRowConditionalFormatPermutation(ownData([rule({type: "formula", formula: "=[@Amount]"})]), bounds, [2, 1, 0], budget());
  const sheets = ownData({...initial.document.sheets, "sheet-1": {...initial.document.sheets["sheet-1"], conditionalFormats}});
  const owners: number[] = [];
  const rewritten = prepareFormulaRewrite({sheets, tables: {}, names: {}, programs: {}, rewrite: (formula, owner) => {
    owners.push(owner.cell!.row);
    return formula.replace("Amount", "Revenue");
  }});
  expect(owners).toEqual([2]);
  expect(rewritten.sheets["sheet-1"].conditionalFormats?.[0]).toMatchObject({formulaAnchor: {row: 2, col: 0}, condition: {formula: "=[@Revenue]"}});
  expect(conditionalFormats[0].condition).toEqual({type: "formula", formula: "=[@Amount]"});
});

it("rejects invalid ownership, duplicate identities and budget failure without altering rules", () => {
  const current = ownData([rule({type: "formula", formula: "=A1"})]);
  expect(() => prepareRowConditionalFormatPermutation(current, bounds, [0, 0, 2], budget())).toThrow("bijection");
  expect(() => prepareRowConditionalFormatPermutation([...current, ...current], bounds, [2, 1, 0], budget())).toThrow("identity");
  expect(() => prepareRowConditionalFormatPermutation([{...current[0], formulaAnchor: {row: -1, col: 0}}], bounds, [2, 1, 0], budget())).toThrow("anchor");
  expect(() => prepareRowConditionalFormatPermutation([{...current[0], ranges: [{...range(2), sheet: "Other"}]}], bounds, [2, 1, 0], budget())).toThrow("owning sheet");
  expect(() => prepareRowConditionalFormatPermutation(current, bounds, [2, 1, 0], createCalculationBudget(resolveCalculationLimits({maxDependencyEdges: 1})))).toThrow("limit");
  expect(prepareRowConditionalFormatPermutation(current, bounds, [0, 1, 2], budget())).toBe(current);
  expect(current[0]).toEqual(rule({type: "formula", formula: "=A1"}));
});
