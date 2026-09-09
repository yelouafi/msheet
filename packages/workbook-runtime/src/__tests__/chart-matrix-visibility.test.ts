import {expect, it, vi} from "vitest";
import {ownData} from "../internal/owned-data";
import {projectChartMatrixVisibility} from "../features/chart-matrix-visibility";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const fixture = () => ({orientation: "columns" as const, hasCategoryLabels: true, hasSeriesLabels: true,
  categories: [0, 1].map(index => ({index, text: `Category ${index}`, fallback: String(index + 1), source: null})),
  series: [{sourceIndex: 0, name: "Values", label: {text: "Values", fallback: "Series 1", source: null},
    values: [0, 1].map(index => ({index, sheetId: "s", row: index + 1, col: 1, cell: null, numericValue: null}))}]});
const queries = () => ({isRowFiltered: vi.fn(() => false), isRowHidden: vi.fn(() => false), isColumnHidden: vi.fn(() => false)});

it("shares owned matrices when visibility is unchanged and never calls exclusion queries", () => {
  const input = ownData(fixture()), query = queries();
  expect(projectChartMatrixVisibility(input, {}, query, budget())).toBe(input);
  for (const call of Object.values(query)) expect(call).not.toHaveBeenCalled();
  const raw = fixture(), captured = projectChartMatrixVisibility(raw, {}, query, budget())!;
  raw.categories[0].text = "Changed";
  expect(captured.categories[0].text).toBe("Category 0");
  expect(Object.isFrozen(captured.series[0].values)).toBe(true);
});

it("keeps alignment, position, coordinate and resource checks on the unchanged path", () => {
  const input = fixture(), query = queries();
  expect(() => projectChartMatrixVisibility({...input, categories: []}, {}, query, budget())).toThrow("align");
  expect(() => projectChartMatrixVisibility({...input, series: [{...input.series[0], values: input.series[0].values.map(point => ({...point, index: 9}))}]}, {}, query, budget())).toThrow("source positions");
  expect(() => projectChartMatrixVisibility({...input, series: [{...input.series[0], values: input.series[0].values.map(point => ({...point, sheetId: null}))}]}, {}, query, budget())).toThrow("Incomplete");
  expect(() => projectChartMatrixVisibility(input, {}, query, createCalculationBudget(resolveCalculationLimits({maxCellReads: 1})))).toThrow("maxCellReads");
  expect(projectChartMatrixVisibility({...input, categories: [], series: [{...input.series[0], values: []}]}, {}, query, budget())).toBeNull();
});
