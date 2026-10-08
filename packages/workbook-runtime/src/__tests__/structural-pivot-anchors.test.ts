import { expect, it } from "vitest";
import { normalizePivotDefinition } from "@msheet/pivot";
import { storeDomainData } from "../model/domain-data";
import { ownData } from "../internal/owned-data";
import { AxisSplice } from "../internal/axis-splice";
import { prepareStructuralPivotAnchors } from "../features/structural-pivot-anchors";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const pivot = ownData({id: "p", name: "P", sourceId: "source", sheetId: "s", anchor: {row: 8, col: 5},
  definition: storeDomainData(normalizePivotDefinition({rowFieldIds: [], columnFieldIds: [], filters: [], measures: []}))});
it("moves only target report anchors and preserves report/source identity", () => {
  const other = ownData({...pivot, id: "other", sheetId: "other"});
  const result = prepareStructuralPivotAnchors({p: pivot, other}, "s", "row", new AxisSplice("insert", 20, 4, 3), budget());
  expect(result.p.anchor).toEqual({row: 11, col: 5});
  expect(result.p.definition).toBe(pivot.definition); expect(result.p.sourceId).toBe("source");
  expect(result.other).toBe(other); expect(pivot.anchor.row).toBe(8);
});
it("retains a report at a valid boundary when deleting its anchor including an axis tail", () => {
  const middle = prepareStructuralPivotAnchors({p: pivot}, "s", "row", new AxisSplice("delete", 20, 7, 3), budget());
  expect(middle.p.anchor.row).toBe(7);
  const tail = prepareStructuralPivotAnchors({p: pivot}, "s", "col", new AxisSplice("delete", 10, 3, 7), budget());
  expect(tail.p.anchor).toEqual({row: 8, col: 3});
});
it("reuses unaffected metadata and fails without mutation on resource exhaustion", () => {
  const input = ownData({p: pivot});
  expect(prepareStructuralPivotAnchors(input, "s", "row", new AxisSplice("insert", 20, 15, 2), budget())).toBe(input);
  expect(() => prepareStructuralPivotAnchors(input, "s", "row", new AxisSplice("insert", 20, 4, 2),
    createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 1})))).toThrow("limit");
  expect(input.p.anchor.row).toBe(8);
});
