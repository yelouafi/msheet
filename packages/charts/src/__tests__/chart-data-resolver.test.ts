import {expect, it} from "vitest";
import {numberBackend} from "@msheet/core/numeric";
import {resolveRangeChartData} from "../index";

it("preserves cell provenance when filtering chart rows", () => {
  const data = [["Region", "Sales"], ["East", 10], ["West", 20]];
  const source = {kind: "range" as const, sheetId: "data", orientation: "columns" as const,
    range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}};
  const options = {getCellData(row: number, col: number) {
    const value = data[row]?.[col];
    return value === undefined ? undefined : {input: String(value), value: typeof value === "number" ? numberBackend.fromNumber(value) : value};
  }};
  const all = resolveRangeChartData(source, options)!;
  const filtered = resolveRangeChartData(source, {...options, includeRow: row => row !== 1})!;
  expect(all.categories).toEqual(["East", "West"]);
  expect(all.series[0].values).toEqual([10, 20]);
  expect(filtered.categories).toEqual(["West"]);
  expect(filtered.series[0]).toMatchObject({values: [20], valueCells: [{row: 2, col: 1}]});
  expect(all.series[0].values).toEqual([10, 20]);
});
