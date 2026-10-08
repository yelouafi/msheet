import {expect, it} from "vitest";
import type {ChartSheetObjectSpec} from "@msheet/core/types";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";
const sheetId = "sheet-1", range = {start: {row: 0, col: 0}, end: {row: 1, col: 0}};
const anchor = {cell: {row: 2, col: 2}, offsetX: 0, offsetY: 0, width: 200, height: 120};
const common = {sheetId, name: "Chart", zIndex: 1, anchor};
function hostileSpecs(update: boolean): ChartSheetObjectSpec[] {
  return [
    {source: {kind: "range", sheetId: "missing-sheet", range, orientation: "columns"}},
    {source: {kind: "range", sheetId, range: {start: range.start, end: {row: 4, col: 0}}, orientation: "columns"}},
    {source: {kind: "table", tableId: "missing-table", orientation: "columns"}},
    {source: {kind: "table", tableId: "table-1", columnIds: ["missing-column"], orientation: "columns"}},
    {source: {kind: "namedRange", name: "MissingName", orientation: "columns"}},
    {categorySource: {sheetId, range: {start: {row: 0, col: 4}, end: {row: 1, col: 4}}}},
    {series: [{valuesSource: update ? {sheetId, range: {start: {row: 0, col: 4}, end: {row: 1, col: 4}}} : {sheetId: "missing-sheet", range}}]},
    {series: [{nameSource: update ? {sheetId: "missing-sheet", cell: {row: 0, col: 0}} : {sheetId, cell: {row: 4, col: 0}}, valuesSource: {sheetId, range}}]},
    {titleOptions: {source: update ? {sheetId: "missing-sheet", cell: {row: 0, col: 0}} : {sheetId, cell: {row: 0, col: 4}}}},
    {axes: {primaryValue: {title: {source: update ? {sheetId, cell: {row: 0, col: 4}} : {sheetId: "missing-sheet", cell: {row: 0, col: 0}}}}}},
    {pivotChart: true, source: {kind: "pivotTableResult", pivotTableId: "missing-pivot-table", orientation: "columns"}},
  ];
}
async function fixture() {
  const runtime = createWorkbookRuntime({rows: 4, cols: 4}, () => {});
  expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Header"}, {row: 1, col: 0, input: "1"}]})).status).toBe("committed");
  expect((await runtime.execute({kind: "table.create", sheetId, name: "Values", start: range.start, end: range.end})).status).toBe("committed");
  return runtime;
}
function reload(runtime: Awaited<ReturnType<typeof fixture>>) {
  const document = runtime.snapshot().document(), restored = loadWorkbookRuntime(JSON.parse(JSON.stringify(document)), {}, () => {});
  expect(restored.status).toBe("loaded");
  if (restored.status === "loaded") {expect(restored.runtime.snapshot().document()).toEqual(document); restored.runtime.dispose();}
}
it("rejects all original hostile chart creation references without reserving the first object ID", async () => {
  const runtime = await fixture();
  try {
    const before = runtime.snapshot();
    for (const chart of hostileSpecs(false)) {
      expect((await runtime.execute({kind: "chart.create", definition: {...common, chart}})).status, JSON.stringify(chart)).toBe("rejected");
      expect(runtime.snapshot().document()).toEqual(before.document()); expect(runtime.snapshot().revision).toBe(before.revision);
    }
    expect(runtime.snapshot().objects(sheetId)).toEqual([]);
    const source = {kind: "pivotTableResult" as const, pivotTableId: "unresolved-ordinary-source", orientation: "columns" as const};
    expect((await runtime.execute({kind: "chart.create", definition: {...common, chart: {source}}})).status).toBe("committed");
    expect(runtime.snapshot().object("object-1")).toMatchObject({chart: {source}}); reload(runtime);
  } finally {runtime.dispose();}
});
it("rejects all original hostile chart updates atomically while retaining ordinary unresolved Pivot sources", async () => {
  const runtime = await fixture();
  try {
    const valid = {source: {kind: "range" as const, sheetId, range, orientation: "columns" as const}};
    expect((await runtime.execute({kind: "chart.create", definition: {...common, chart: valid}})).status).toBe("committed");
    const before = runtime.snapshot();
    for (const patch of hostileSpecs(true)) {
      expect((await runtime.execute({kind: "chart.update", objectId: "object-1", definition: {...common, chart: {...valid, ...patch}}})).status, JSON.stringify(patch)).toBe("rejected");
      expect(runtime.snapshot().document()).toEqual(before.document()); expect(runtime.snapshot().revision).toBe(before.revision);
    }
    const source = {kind: "pivotTableResult" as const, pivotTableId: "unresolved-ordinary-source", orientation: "rows" as const};
    expect((await runtime.execute({kind: "chart.update", objectId: "object-1", definition: {...common, chart: {source}}})).status).toBe("committed");
    expect(runtime.snapshot().object("object-1")).toMatchObject({chart: {source}}); reload(runtime);
  } finally {runtime.dispose();}
});
