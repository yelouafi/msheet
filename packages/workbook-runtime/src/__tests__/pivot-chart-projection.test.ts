import { expect, it } from "vitest";
import { projectPivotChart } from "../features/project-pivot-chart";
import type { PivotTabularLayout, PivotTabularLayoutCell } from "@msheet/pivot";
import { storeDomainData } from "../model/domain-data";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = (limits = {}) => createCalculationBudget(resolveCalculationLimits(limits));
const member = (fieldId: string, memberId: string) => ({fieldId, memberId, memberKey: memberId, value: memberId, displayValue: memberId});
const measure = {id: "sum", caption: "Sum"};
const cell = (row: number, col: number, r: string[], c: string[], value: number, role: PivotTabularLayoutCell["role"] = "value"): PivotTabularLayoutCell => ({
  offset: {row, col}, role, value: {kind: "number", value}, coordinates: {row: r.map(id => member("r", id)), column: c.map(id => member("c", id)), measureId: "sum"},
});
const layout = (cells: PivotTabularLayoutCell[]): PivotTabularLayout => ({width: 5, height: 5, headerRowCount: 1, rowHeaderColumnCount: 1, cells});
const format = (m: {readonly memberId: string}) => m.memberId;

it("excludes totals and preserves missing intersections without compacting coordinates", () => {
  const input = storeDomainData(layout([cell(2, 1, ["West"], ["Apples"], 5), cell(1, 2, ["East"], ["Pears"], 20),
    cell(1, 1, ["East"], ["Apples"], 10), cell(3, 1, [], ["Apples"], 15, "columnGrandTotal"),
    cell(1, 3, ["East"], [], 30, "rowGrandTotal"), cell(3, 3, [], [], 35, "grandTotal")]));
  const result = projectPivotChart(input, [measure], format, budget())!;
  expect(result.categories.map(c => c.text)).toEqual(["East", "West"]);
  expect(result.series.map(s => [s.name, s.points.map(p => [p.index, p.offset, p.value])])).toEqual([
    ["Apples", [[0, {row: 1, col: 1}, {kind: "number", value: 10}], [1, {row: 2, col: 1}, {kind: "number", value: 5}]]],
    ["Pears", [[0, {row: 1, col: 2}, {kind: "number", value: 20}], [1, null, null]]],
  ]);
  expect(Object.isFrozen(result.series[0].points[0].offset)).toBe(true);
});

it("uses aggregate cells for row-only, column-only and scalar reports", () => {
  for (const [r, c, role] of [[ ["East"], [], "rowGrandTotal" ], [[], ["Apples"], "columnGrandTotal"], [[], [], "grandTotal"]] as const) {
    const result = projectPivotChart(storeDomainData(layout([cell(1, 1, [...r], [...c], 8, role)])), [measure], format, budget())!;
    expect(result.series[0].name).toBe("Sum");
    expect(result.categories[0].text).toBe(r[0] ?? c[0] ?? "Total");
  }
});

it("rejects duplicate semantic coordinates and bounded allocation failures", () => {
  const sample = cell(1, 1, ["East"], ["Apples"], 10);
  expect(() => projectPivotChart(storeDomainData(layout([sample, {...sample, offset: {row: 2, col: 2}}])), [measure], format, budget())).toThrow("Duplicate");
  expect(() => projectPivotChart(storeDomainData(layout([sample])), [], format, budget())).toThrow("missing measure");
  expect(() => projectPivotChart(storeDomainData(layout([sample])), [measure], format, budget({maxMaterializedCells: 1}))).toThrow("Calculation limit");
});
