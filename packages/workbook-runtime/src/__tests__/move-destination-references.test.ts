import {expect, it} from "vitest";
import {moveCellHyperlink} from "../features/move-cell-hyperlink";
import {moveNameTargets} from "../features/move-name-targets";
import {moveChartReferences} from "../features/move-chart-references";
import {movePivotSources} from "../features/move-pivot-sources";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const move = {sourceSheetId: "source", targetSheetId: "target", targetSheetName: "Target",
  bounds: {topLeft: {row: 0, col: 0}, bottomRight: {row: 0, col: 1}}, start: {row: 3, col: 3}};
const range = {start: {row: 3, col: 3}, end: {row: 3, col: 4}};
it("rejects destination-sheet direct owners that cannot represent invalidated targets", () => {
  const reference = {sheetId: "target", range};
  expect(() => moveCellHyperlink({kind: "range", ...reference}, move, budget())).toThrow(/overwritten destination/);
  expect(() => moveCellHyperlink({kind: "range", sheetId: "target", areas: [range]}, move, budget())).toThrow(/overwritten destination/);
  expect(() => moveNameTargets({VALUES: {name: "Values", sheetId: "target", ...range}}, move, budget())).toThrow(/overwritten destination/);
  const anchor = {cell: {row: 0, col: 0}, offsetX: 0, offsetY: 0, width: 100, height: 100};
  expect(() => moveChartReferences({c: {id: "c", name: "Chart", kind: "chart", sheetId: "host", zIndex: 0, anchor,
    chart: {categorySource: reference}}}, move, budget())).toThrow(/overwritten destination/);
  expect(() => moveChartReferences({c: {id: "c", name: "Chart", kind: "chart", sheetId: "host", zIndex: 0, anchor,
    chart: {categorySource: {sheetId: "target", areas: [range]}}}}, move, budget())).toThrow(/overwritten destination/);
  expect(() => movePivotSources({p: {id: "p", kind: "range", revision: 1, refreshPolicy: "manual", ...reference, fieldIds: ["a", "b"]}}, move, budget())).toThrow(/overwritten destination/);
  expect(() => movePivotSources({p: {id: "p", kind: "region", revision: 1, refreshPolicy: "manual", sheetId: "target",
    headerRow: null, dataRange: range, fields: [{id: "a", name: "A", sourceColumn: 3}, {id: "b", name: "B", sourceColumn: 4}]}}, move, budget())).toThrow(/overwritten destination/);
});
