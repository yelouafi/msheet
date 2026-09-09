import { expect, it } from "vitest";
import { ownData } from "../internal/owned-data";
import { AxisSplice } from "../internal/axis-splice";
import { prepareStructuralAxisMetadata } from "../features/structural-axis-metadata";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = (limits = {}) => createCalculationBudget(resolveCalculationLimits(limits));

it("moves dimension and manual visibility overrides while inserted indices use defaults", () => {
  const input = ownData({sizes: {0: 30, 2: 60, 4: 90}, hidden: {1: true, 3: false}, frozen: 3});
  const inserted = prepareStructuralAxisMetadata(input, new AxisSplice("insert", 10, 2, 2), budget());
  expect(inserted).toEqual({sizes: {0: 30, 4: 60, 6: 90}, hidden: {1: true, 5: false}, frozen: 5});
  expect(prepareStructuralAxisMetadata(inserted, new AxisSplice("delete", 10, 2, 2), budget())).toEqual(input);
  const deleted = prepareStructuralAxisMetadata(input, new AxisSplice("delete", 10, 1, 3), budget());
  expect(deleted).toEqual({sizes: {0: 30, 1: 90}, hidden: {}, frozen: 1});
  expect(input.sizes[2]).toBe(60);
});

it("keeps frozen-prefix semantics at insertion and deletion boundaries", () => {
  const input = ownData({sizes: {}, frozen: 3});
  expect(prepareStructuralAxisMetadata(input, new AxisSplice("insert", 10, 0, 2), budget()).frozen).toBe(5);
  expect(prepareStructuralAxisMetadata(input, new AxisSplice("insert", 10, 3, 2), budget())).toBe(input);
  expect(prepareStructuralAxisMetadata(input, new AxisSplice("delete", 10, 0, 3), budget()).frozen).toBe(0);
  expect(prepareStructuralAxisMetadata(input, new AxisSplice("delete", 10, 3, 7), budget()).frozen).toBe(3);
  expect(prepareStructuralAxisMetadata({sizes: {}, frozen: 0}, new AxisSplice("insert", 10, 0, 2), budget()).frozen).toBe(0);
});

it("preserves absent metadata and bounds sparse traversal without changing source records", () => {
  const empty = ownData({sizes: {}});
  expect(prepareStructuralAxisMetadata(empty, new AxisSplice("delete", 10, 0, 1), budget())).toBe(empty);
  const input = ownData({sizes: {0: 30, 100_000_000: 40}});
  const splice = new AxisSplice("insert", 100_000_002, 0, 1);
  expect(prepareStructuralAxisMetadata(input, splice, budget({maxCellReads: 2, maxMaterializedCells: 2}))).toEqual({sizes: {1: 30, 100_000_001: 40}});
  for (const limits of [{maxCellReads: 1}, {maxMaterializedCells: 1}]) expect(() => prepareStructuralAxisMetadata(input, splice, budget(limits))).toThrow("Calculation limit");
  expect(input.sizes[0]).toBe(30);
  expect(() => prepareStructuralAxisMetadata({sizes: Object.fromEntries([["01", 20]])}, splice, budget())).toThrow("Noncanonical");
});
