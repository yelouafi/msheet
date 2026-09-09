import { expect, it } from "vitest";
import { createPivotMemberId } from "@msheet/pivot";
import { copySheetChart } from "../features/sheet-copy-chart";
import { ownData } from "../internal/owned-data";
import type { ChartSheetObjectSpec } from "../model/chart";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const mapping = {sheets: {s: "copy"}, tables: {t: "new-t"}, columns: {a: "new-a", b: "new-b"}, pivots: {p: "new-p"}, reportFields: {"new-p": {a: "new-a"}}};
const range = {start: {row: 0, col: 0}, end: {row: 3, col: 0}};

it("maps an explicit local name scope only when its owning sheet is copied", () => {
  for (const scope of [{kind: "workbook" as const}, {kind: "worksheet" as const, sheetId: "s"}, {kind: "worksheet" as const, sheetId: "external"}]) {
    const chart: ChartSheetObjectSpec = {source: {kind: "namedRange", name: "Data", scope, orientation: "columns"}};
    expect(copySheetChart(chart, mapping, budget()).source).toEqual({...chart.source,
      scope: scope.kind === "worksheet" && scope.sheetId === "s" ? {...scope, sheetId: "copy"} : scope});
  }
});

it("copies chart source and explicit references without joining disjoint areas or changing external data", () => {
  const chart = ownData<ChartSheetObjectSpec>({type: "bubble", title: "s", source: {kind: "range", sheetId: "s", areas: [range, {start: {row: 9, col: 0}, end: {row: 10, col: 0}}], orientation: "columns"},
    categorySource: {sheetId: "s", range}, series: [{name: "s", nameSource: {sheetId: "s", cell: range.start},
      valuesSource: {sheetId: "s", range}, xValuesSource: {sheetId: "external", range}, bubbleSizeSource: {sheetId: "s", areas: [range]}}]});
  const copied = copySheetChart(chart, mapping, budget());
  expect(copied).toMatchObject({title: "s", source: {sheetId: "copy", areas: chart.source!.kind === "range" ? chart.source!.areas : []},
    categorySource: {sheetId: "copy", range}, series: [{name: "s", nameSource: {sheetId: "copy"}, valuesSource: {sheetId: "copy"},
      xValuesSource: {sheetId: "external"}, bubbleSizeSource: {sheetId: "copy", areas: [range]}}]});
  expect(chart.categorySource?.sheetId).toBe("s");
});

it("maps selected table columns in order only when their table is copied", () => {
  for (const tableId of ["t", "external"]) {
    const chart = ownData<ChartSheetObjectSpec>({source: {kind: "table", tableId, columnIds: ["b", "a"], orientation: "columns", includeTotals: true}});
    const copied = copySheetChart(chart, mapping, budget());
    expect(copied.source).toEqual({...chart.source, tableId: tableId === "t" ? "new-t" : tableId, columnIds: tableId === "t" ? ["new-b", "new-a"] : ["b", "a"]});
    if (tableId === "t") expect(() => copySheetChart(chart, {...mapping, columns: {}}, budget())).toThrow("table column");
  }
});

it("keeps Pivot series presentation attached to remapped member identities", () => {
  const key = (fieldId: string) => JSON.stringify([JSON.stringify([createPivotMemberId([{fieldId, itemKey: "string:1:a"}])]), "sum"]);
  const chart = ownData<ChartSheetObjectSpec>({source: {kind: "pivotTableResult", pivotTableId: "p", orientation: "columns"},
    series: [{semanticKey: key("a"), color: "#ff0000"}, {semanticKey: "retired", name: "Retained"}]});
  const copied = copySheetChart(chart, mapping, budget());
  expect(copied).toMatchObject({source: {pivotTableId: "new-p"}, series: [{semanticKey: key("new-a"), color: "#ff0000"}, {semanticKey: "retired"}]});
  expect(() => copySheetChart(chart, {...mapping, reportFields: {}}, budget())).toThrow("field map");
  expect(() => copySheetChart(chart, mapping, createCalculationBudget(resolveCalculationLimits({maxExpressionSteps: 5})))).toThrow("maxExpressionSteps");
  expect(chart.series![0]!.semanticKey).toBe(key("a"));
});
