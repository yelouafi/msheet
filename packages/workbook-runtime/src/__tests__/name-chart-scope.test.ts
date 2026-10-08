import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";
const sheetId = "sheet-1", local = {kind: "worksheet" as const, sheetId};
const chart = {sheetId, name: "Chart", zIndex: 0,
  anchor: {cell: {row: 3, col: 3}, offsetX: 0, offsetY: 0, width: 200, height: 100}};

it("copies explicit local chart scopes and detaches external consumers when that scope is deleted", async () => {
  const runtime = createWorkbookRuntime({rows: 12, cols: 12}, () => {});
  for (const command of [
    {kind: "sheet.create", name: "Other"},
    {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Value"}, {row: 1, col: 0, input: "5"}]},
    {kind: "name.setRange", name: "Data", sheetId, start: {row: 0, col: 0}, end: {row: 1, col: 0}, scope: local},
    {kind: "name.setRange", name: "Data", sheetId: "sheet-2", start: {row: 0, col: 0}, end: {row: 1, col: 0}},
    ...[sheetId, "sheet-2"].map(sheetId => ({kind: "chart.create" as const, definition: {...chart, sheetId,
      chart: {source: {kind: "namedRange" as const, name: "Data", scope: local, orientation: "columns" as const}}}})),
    {kind: "sheet.duplicate", sheetId, beforeSheetId: null},
    {kind: "cells.write", sheetId: "sheet-3", writes: [{row: 1, col: 0, input: "7"}]},
  ] satisfies WorkbookCommand[]) expect((await runtime.execute(command)).status).toBe("committed");
  expect(runtime.snapshot().chartData("object-2")!.series[0].points[0].y.numericValue).toBe(5);
  expect(runtime.snapshot().chartData("object-3")!.series[0].points[0].y.numericValue).toBe(7);
  expect(runtime.snapshot().object("object-3")).toMatchObject({chart: {source: {scope: {kind: "worksheet", sheetId: "sheet-3"}}}});
  expect((await runtime.execute({kind: "sheet.delete", sheetId})).status).toBe("committed");
  const external = runtime.snapshot().object("object-2");
  if (external?.kind !== "chart") throw Error("Missing chart");
  expect(external.chart?.source).toBeUndefined();
  expect(runtime.snapshot().chartData("object-3")!.series[0].points[0].y.numericValue).toBe(7);
  expect(loadWorkbookRuntime(runtime.snapshot().document(), {}, () => {}).status).toBe("loaded");
});

it.each(["global", "local"] as const)("preserves chart identity through a %s rename capture without a workbook qualifier", async direction => {
  const runtime = createWorkbookRuntime({rows: 12, cols: 12}, () => {});
  const sourceName = direction === "global" ? "Sales" : "Revenue";
  for (const command of [
    {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Value"}, {row: 1, col: 0, input: "5"},
      {row: 0, col: 2, input: "Other"}, {row: 1, col: 2, input: "9"}]},
    {kind: "name.setRange", name: sourceName, sheetId, start: {row: 0, col: 0}, end: {row: 1, col: 0}},
    {kind: "name.setRange", name: direction === "global" ? "Revenue" : "Sales", sheetId, start: {row: 0, col: 2}, end: {row: 1, col: 2}, scope: local},
    {kind: "chart.create", definition: {...chart, chart: {type: "column", source: {kind: "namedRange", name: sourceName, orientation: "columns"}}}},
  ] satisfies WorkbookCommand[]) expect((await runtime.execute(command)).status).toBe("committed");
  const before = runtime.snapshot(), series = before.chartData("object-1")!.series;
  const renamed = await runtime.execute({kind: "name.rename", name: "Sales", newName: "Revenue", ...(direction === "local" ? {scope: local} : {})});
  expect(renamed.status, JSON.stringify(renamed)).toBe("committed");
  if (renamed.status !== "committed") throw Error(renamed.status);
  const after = runtime.snapshot().document();
  expect(runtime.snapshot().object("object-1")).toMatchObject({chart: {source: {name: "Revenue", scope: {kind: "workbook"}}}});
  expect(runtime.snapshot().chartData("object-1")!.series).toEqual(series);
  await runtime.restore(renamed.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
  await runtime.restore(renamed.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
  const loaded = loadWorkbookRuntime(after, {}, () => {});
  expect(loaded.status, JSON.stringify(loaded)).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(loaded.status);
  const next = loaded.runtime;
  expect(next.snapshot().chartData("object-1")!.series).toEqual(series);
  expect((await next.execute({kind: "name.rename", name: "Revenue", newName: "Results"})).status).toBe("committed");
  expect((await next.execute({kind: "name.setRange", name: "Results", sheetId, start: {row: 0, col: 2}, end: {row: 1, col: 2}})).status).toBe("committed");
  expect(next.snapshot().chartData("object-1")!.series[0].points[0].y.numericValue).toBe(9);
  expect((await next.execute({kind: "name.setRange", name: "Results", sheetId, start: {row: 0, col: 0}, end: {row: 1, col: 0}, scope: local})).status).toBe("committed");
  expect((await next.execute({kind: "name.remove", name: "Results"})).status).toBe("committed");
  const object = next.snapshot().object("object-1");
  if (object?.kind !== "chart") throw Error("Missing chart");
  expect(object.chart?.source).toBeUndefined();
});

it("resolves exact static name scopes and rejects malformed scope data without invoking accessors", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "name.setRange", name: "Data", sheetId, start: {row: 0, col: 0}});
  await runtime.execute({kind: "name.setRange", name: "Data", sheetId, start: {row: 2, col: 2}, scope: local});
  expect(runtime.snapshot().staticNamedReference(sheetId, "Data", {kind: "workbook"})).toMatchObject({areas: [{range: {start: {row: 0, col: 0}}}]});
  expect(runtime.snapshot().staticNamedReference(sheetId, "Data", local)).toMatchObject({areas: [{range: {start: {row: 2, col: 2}}}]});
  let called = false;
  const invalid = {get kind() {called = true; return "workbook" as const;}};
  expect(() => runtime.snapshot().staticNamedReference(sheetId, "Data", invalid)).toThrow();
  expect(called).toBe(false);
  const before = runtime.snapshot();
  for (const scope of [{kind: "wrong"}, {kind: "workbook", sheetId}, {kind: "worksheet", sheetId: "missing"}]) {
    const command = {kind: "chart.create", definition: {...chart, chart: {source: {kind: "namedRange", name: "Data", orientation: "columns", scope}}}};
    expect((await runtime.execute(command as WorkbookCommand)).status).toBe("rejected");
    expect(runtime.snapshot()).toBe(before);
  }
});
