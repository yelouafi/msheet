import {expect, it} from "vitest";
import {moveNameTargets} from "../features/move-name-targets";
import {ownData} from "../internal/owned-data";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
import {resolveStoredName} from "../features/names";
import type {AuthoredName} from "../model/workbook";
const budget = (limits = {}) => createCalculationBudget(resolveCalculationLimits(limits));
const move = {sourceSheetId: "s", targetSheetId: "t", targetSheetName: "Target",
  bounds: {topLeft: {row: 1, col: 1}, bottomRight: {row: 4, col: 2}}, start: {row: 8, col: 3}};
const name = (): AuthoredName => ({name: "Values", sheetId: "s", start: {row: 4, col: 2}, end: {row: 1, col: 1}, comment: "Keep"});

it("moves reversed targets without moving worksheet lookup scope or changing identity", () => {
  const original = ownData({VALUES: name(), "worksheet:s:VALUES": {...name(), scope: {kind: "worksheet" as const, sheetId: "s"}}});
  const next = moveNameTargets(original, move, budget());
  expect(Object.keys(next)).toEqual(Object.keys(original));
  for (const value of Object.values(next)) expect(value).toMatchObject({sheetId: "t", start: {row: 11, col: 4}, end: {row: 8, col: 3}, comment: "Keep"});
  expect(next["worksheet:s:VALUES"].scope).toEqual({kind: "worksheet", sheetId: "s"});
  expect(resolveStoredName(next, "Values", "s", undefined, () => undefined, null)).toBe(next["worksheet:s:VALUES"]);
  expect(resolveStoredName(next, "Values", "t", undefined, () => undefined, null)).toBe(next.VALUES);
  expect(original.VALUES.start).toEqual({row: 4, col: 2});
});

it("rejects partial targets and exhausted budgets without changing earlier names", () => {
  const original = ownData({VALUES: name(), PARTIAL: {...name(), name: "Partial", end: {row: 0, col: 1}}});
  expect(() => moveNameTargets(original, move, budget())).toThrow(/partially/);
  expect(original.VALUES.sheetId).toBe("s");
  expect(() => moveNameTargets({VALUES: name()}, move, budget({maxMaterializedCells: 1}))).toThrow(/maxMaterializedCells/);
});

it("keeps formula owners and tombstones unchanged and makes self-moves identity no-ops", () => {
  const original = ownData({FORMULA: {...name(), name: "Formula", refersTo: "=B2", baseCell: {row: 2, col: 2}},
    BROKEN: {...name(), name: "Broken", referenceError: "#REF!" as const},
    ELSEWHERE: {...name(), name: "Elsewhere", sheetId: "other"}});
  expect(moveNameTargets(original, move, budget())).toBe(original);
  const direct = ownData({VALUES: name()});
  expect(moveNameTargets(direct, {...move, targetSheetId: "s", targetSheetName: "Source", start: move.bounds.topLeft}, budget())).toBe(direct);
});

it("projects million-row targets with bounded sparse work", () => {
  const original = ownData({VALUES: {...name(), start: {row: 0, col: 0}, end: {row: 999_999, col: 0}}});
  const next = moveNameTargets(original, {...move, bounds: {topLeft: {row: 0, col: 0}, bottomRight: {row: 999_999, col: 0}}, start: {row: 0, col: 5}},
    budget({maxCellReads: 1, maxMaterializedCells: 2, maxDependencyEdges: 1}));
  expect(next.VALUES).toMatchObject({sheetId: "t", start: {row: 0, col: 5}, end: {row: 999_999, col: 5}});
});
