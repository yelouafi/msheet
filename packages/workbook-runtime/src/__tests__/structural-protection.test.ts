import { expect, it } from "vitest";
import { DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS } from "@msheet/core/protection";
import type { WorksheetProtection } from "@msheet/core/types";
import { ownData } from "../internal/owned-data";
import { AxisSplice } from "../internal/axis-splice";
import { prepareStructuralProtection } from "../features/structural-protection";
import { decodeDocumentProtection } from "../features/document-protection";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = (limits = {}) => createCalculationBudget(resolveCalculationLimits(limits));
const range = (start: number, end: number) => ({start: {row: start, col: 1}, end: {row: end, col: 3}});
const protection = () => ownData<WorksheetProtection>({permissions: DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS,
  verifier: {kind: "legacy", hash: "ABCD"}, editableRanges: [
    {name: "Protected", ranges: [range(0, 5), range(7, 8)], access: {kind: "password", verifier: {kind: "legacy", hash: "1234"}}},
    {name: "Open", ranges: [range(1, 2)], access: {kind: "open"}},
  ]});

it("removes deleted coverage while preserving the exact worksheet and range access policies", () => {
  const current = protection();
  const result = prepareStructuralProtection(current, "row", new AxisSplice("delete", 10, 1, 3), budget());
  expect(result?.editableRanges).toEqual([{name: "Protected", ranges: [range(0, 2), range(4, 5)], access: current.editableRanges![0].access}]);
  expect(result?.permissions).toBe(current.permissions);
  expect(result?.verifier).toBe(current.verifier);
  expect(result?.editableRanges?.[0].access).toBe(current.editableRanges![0].access);
  expect(decodeDocumentProtection(result, {rows: 10, cols: 10}, budget())).toEqual(result);
  expect(current.editableRanges).toHaveLength(2);
});

it("expands interior insertions and removes all deleted entries without unprotecting the worksheet", () => {
  const current = protection();
  const inserted = prepareStructuralProtection(current, "col", new AxisSplice("insert", 10, 2, 2), budget());
  expect(inserted?.editableRanges?.[0].ranges[0]).toEqual({start: {row: 0, col: 1}, end: {row: 5, col: 5}});
  expect(prepareStructuralProtection(inserted, "col", new AxisSplice("delete", 10, 2, 2), budget())).toEqual(current);
  const deleted = prepareStructuralProtection(current, "col", new AxisSplice("delete", 10, 1, 3), budget());
  expect(deleted?.editableRanges).toEqual([]);
  expect(deleted?.verifier).toBe(current.verifier);
  expect(decodeDocumentProtection(deleted, {rows: 10, cols: 10}, budget())).toEqual(deleted);
});

it("retains no-op identity and rejects resource exhaustion without changing protection", () => {
  const current = protection();
  expect(prepareStructuralProtection(current, "row", new AxisSplice("insert", 10, 9, 1), budget())).toBe(current);
  expect(prepareStructuralProtection(undefined, "row", new AxisSplice("insert", 10, 0, 1), budget())).toBeUndefined();
  for (const limits of [{maxCellReads: 1}, {maxMaterializedCells: 1}])
    expect(() => prepareStructuralProtection(current, "row", new AxisSplice("insert", 10, 0, 1), budget(limits))).toThrow("Calculation limit");
  expect(current.editableRanges?.[0].ranges[0]).toEqual(range(0, 5));
});
