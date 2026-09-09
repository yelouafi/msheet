import {expect, it} from "vitest";
import {moveRangeRulePlacements} from "../features/move-range-rule-placements";
import {ownData} from "../internal/owned-data";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const source = {id: "a", rows: 1_000_000, cols: 100}, target = {...source, id: "b"};
const range = (first: number, last: number) => ({start: {row: first, col: 0}, end: {row: last, col: 0}});
const bounds = {topLeft: {row: 0, col: 0}, bottomRight: {row: 1, col: 0}};
const rule = (id: string, first: number, last: number) => ownData({id, ranges: [range(first, last)], priority: 2, stopIfTrue: true,
  condition: {type: "formula" as const, formula: "=B99>0"}, formulaAnchor: {row: 98, col: 1}, format: {bold: true}});

it("plans overlapping same-sheet moves from original coverage without changing rule population or basis", () => {
  const original = rule("cf", 0, 4), rules = [original];
  const result = moveRangeRulePlacements(rules, rules, source, source, bounds, {row: 1, col: 0}, 10, ["cf"], budget());
  expect(result.placements.map(item => ({kind: item.kind, id: item.id, ranges: item.ranges}))).toEqual([
    {kind: "retained", id: "cf", ranges: [range(3, 4)]}, {kind: "moved", id: "cf", ranges: [range(1, 2)]},
  ]);
  expect(result.nextRule).toBe(10);
  expect(result.placements.every(item => item.rule === original)).toBe(true);
  expect(original.ranges).toEqual([range(0, 4)]);
  expect(result.placements[1].rule.formulaAnchor).toEqual({row: 98, col: 1});
});

it("preserves whole-rule identities across sheets and allocates exactly once for each split", () => {
  const whole = rule("whole", 0, 1), split = rule("split", 0, 4), outside = rule("outside", 8, 9);
  const result = moveRangeRulePlacements([whole, split, outside], [rule("destination", 4, 8)], source, target,
    bounds, {row: 5, col: 0}, 10, ["whole", "split", "outside", "destination"], budget());
  expect(result.placements.map(item => ({kind: item.kind, id: item.id, sheetId: item.sheetId, ranges: item.ranges}))).toEqual([
    {kind: "retained", id: "destination", sheetId: "b", ranges: [range(4, 4), range(7, 8)]},
    {kind: "moved", id: "whole", sheetId: "b", ranges: [range(5, 6)]},
    {kind: "retained", id: "split", sheetId: "a", ranges: [range(2, 4)]},
    {kind: "moved", id: "rule-10", sheetId: "b", ranges: [range(5, 6)]},
    {kind: "retained", id: "outside", sheetId: "a", ranges: [range(8, 9)]},
  ]);
  expect(result.nextRule).toBe(11);
  expect(result.placements.find(item => item.id === "rule-10")?.rule).toBe(split);
});

it("clears target rule coverage for source gaps and preserves one multi-range validation owner", () => {
  const validation = ownData({id: "v", ranges: [range(0, 0), range(2, 2)], allowBlank: false,
    invalidBehavior: "reject" as const, condition: {kind: "boolean" as const}});
  const destination = {...validation, id: "target", ranges: [range(5, 7)]};
  const result = moveRangeRulePlacements([validation], [destination], source, target,
    {...bounds, bottomRight: {row: 2, col: 0}}, {row: 5, col: 0}, 10, ["v", "target"], budget());
  expect(result.placements).toHaveLength(1);
  expect(result.placements[0]).toMatchObject({id: "v", kind: "moved", sheetId: "b", ranges: [range(5, 5), range(7, 7)]});
  expect(result.nextRule).toBe(10);
});

it("bounds sparse rule movement and rejects identity collisions without changing captured owners", () => {
  const original = rule("cf", 0, 999_999), originalRules = [original];
  const result = moveRangeRulePlacements(originalRules, [], source, target,
    {topLeft: {row: 0, col: 0}, bottomRight: {row: 999_999, col: 0}}, {row: 0, col: 1}, 10, ["cf"],
    createCalculationBudget(resolveCalculationLimits({maxCellReads: 10, maxMaterializedCells: 20, maxDependencyEdges: 100})));
  expect(result.placements).toHaveLength(1);
  expect(result.placements[0].ranges).toEqual([{start: {row: 0, col: 1}, end: {row: 999_999, col: 1}}]);
  for (const cursor of [10, Number.MAX_SAFE_INTEGER])
    expect(() => moveRangeRulePlacements(originalRules, [], source, target, bounds, {row: 5, col: 0}, cursor,
      ["cf", "rule-10"], budget())).toThrow(/collides|exhausted/);
  expect(() => moveRangeRulePlacements(originalRules, [], source, target, bounds, {row: 5, col: 0}, 10, [], budget())).toThrow(/catalog/);
  expect(() => moveRangeRulePlacements(originalRules, [...originalRules], source, source, bounds, {row: 5, col: 0}, 10, ["cf"], budget())).toThrow(/captured/);
  expect(original.ranges).toEqual([range(0, 999_999)]);
});

it("clips original coverage against a destination that grows the same worksheet", () => {
  const rules = [rule("cf", 0, 9)], original = {...source, rows: 10}, expanded = {...original, rows: 12};
  const result = moveRangeRulePlacements(rules, rules, original, expanded,
    {...bounds, bottomRight: {row: 3, col: 0}}, {row: 8, col: 0}, 10, ["cf"], budget());
  expect(result.placements.map(item => item.ranges)).toEqual([[range(4, 7)], [range(8, 11)]]);
  expect(result.nextRule).toBe(10);
});
