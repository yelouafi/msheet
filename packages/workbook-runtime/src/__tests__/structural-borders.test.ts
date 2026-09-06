import { expect, it } from "vitest";
import { ownData } from "../internal/owned-data";
import { AxisSplice } from "../internal/axis-splice";
import { prepareStructuralBorders } from "../features/structural-borders";
import { decodeDocumentBorders } from "../features/document-borders";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = (limits = {}) => createCalculationBudget(resolveCalculationLimits(limits));
const a = ownData({style: {color: "#111111", width: 1, lineStyle: "solid" as const}, order: 3});
const b = ownData({style: {color: "#222222", width: 2, lineStyle: "dashed" as const}, order: 9});

it("splits a shared edge on insertion and restores both owners with their original precedence", () => {
  for (const [axis, prefix] of [["row", "h"], ["col", "v"]] as const) {
    const current = ownData({[`${prefix}:2:1`]: {start: a, end: b}});
    const result = prepareStructuralBorders(current, axis, new AxisSplice("insert", 10, 2, 2), budget());
    expect(result).toEqual({[`${prefix}:2:1`]: {start: a}, [`${prefix}:4:1`]: {end: b}});
    expect(result[`${prefix}:4:1`].end).toBe(b);
    expect(decodeDocumentBorders(result, {rows: 12, cols: 12}, budget()).edges).toEqual(result);
    expect(prepareStructuralBorders(result, axis, new AxisSplice("delete", 12, 2, 2), budget())).toEqual(current);
  }
});

it("joins surviving sides after deletion and discards only contributions owned by deleted cells", () => {
  const current = ownData({"h:2:1": {start: a, end: b}, "h:4:1": {start: b, end: a}, "v:1:2": {end: b}});
  const result = prepareStructuralBorders(current, "row", new AxisSplice("delete", 10, 2, 2), budget());
  expect(result).toEqual({"h:2:1": {start: a, end: a}});
  expect(current["h:2:1"].end).toBe(b);
});

it("shifts perpendicular edges, retains no-op identity and bounds sparse maps", () => {
  const current = ownData({"v:1:100000000": {start: a, end: b}});
  const splice = new AxisSplice("insert", 100_000_001, 0, 1);
  expect(prepareStructuralBorders(current, "row", splice, budget({maxCellReads: 1, maxMaterializedCells: 2}))).toEqual({"v:1:100000001": {start: a, end: b}});
  expect(() => prepareStructuralBorders(current, "row", splice, budget({maxMaterializedCells: 1}))).toThrow("Calculation limit");
  expect(prepareStructuralBorders(current, "row", new AxisSplice("insert", 100_000_001, 100_000_001, 1), budget())).toBe(current);
});
