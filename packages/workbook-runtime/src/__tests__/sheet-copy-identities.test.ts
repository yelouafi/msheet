import { expect, it } from "vitest";
import { prepareSheetCopyIdentities, type SheetCopyIdentityCatalog } from "../features/sheet-copy-identities";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const cursors = {nextSheet: 5, nextTable: 6, nextTableColumn: 7, nextRule: 8, nextObject: 9, nextPivot: 10, nextPivotField: 11, nextBorderOrder: 12};
const catalog = (): SheetCopyIdentityCatalog => ({sheets: ["source"], tables: ["t"], columns: ["c"], rules: ["r"], objects: ["o"], outlines: ["g"], pivots: ["p"], pivotSources: ["s"], pivotFields: ["f"]});
const budget = () => createCalculationBudget(resolveCalculationLimits());

it("reserves deterministic independent identities with shared allocator namespaces", () => {
  const copied = catalog(), before = {...cursors};
  const plan = prepareSheetCopyIdentities(cursors, copied, copied, budget());
  expect(plan.mapping).toEqual({sheets: {source: "sheet-5"}, tables: {t: "table-6"}, columns: {c: "column-7"},
    rules: {r: "rule-8"}, objects: {o: "object-9"}, outlines: {g: "outline-10"}, pivots: {p: "pivot-10"},
    pivotSources: {s: "pivot-source-11"}, pivotFields: {f: "pivot-field-11"}});
  expect(plan.identities).toEqual({...cursors, nextSheet: 6, nextTable: 7, nextTableColumn: 8, nextRule: 9, nextObject: 11, nextPivot: 12, nextPivotField: 12});
  expect(cursors).toEqual(before);
  expect(Object.isFrozen(plan.mapping.tables)).toBe(true);
  expect(prepareSheetCopyIdentities(cursors, copied, copied, budget())).toEqual(plan);
});

it("leaves cursors untouched after late exhaustion, budget failure or an occupied target", () => {
  const copied = catalog(), exhausted = {...cursors, nextPivotField: Number.MAX_SAFE_INTEGER}, before = {...exhausted};
  expect(() => prepareSheetCopyIdentities(exhausted, copied, copied, budget())).toThrow("exhausted");
  expect(exhausted).toEqual(before);
  expect(() => prepareSheetCopyIdentities(cursors, copied, copied,
    createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 10})))).toThrow("maxMaterializedCells");
  expect(() => prepareSheetCopyIdentities(cursors, copied, {...copied, pivotFields: ["f", "pivot-field-11"]}, budget())).toThrow("collides");
  expect(cursors.nextSheet).toBe(5);
  expect(() => prepareSheetCopyIdentities(cursors, {...copied, tables: ["t", "table-6"]}, copied, budget())).toThrow("copied owner");
  expect(() => prepareSheetCopyIdentities(cursors, {...copied, tables: ["t", "t"]}, copied, budget())).toThrow("copied owner");
});
