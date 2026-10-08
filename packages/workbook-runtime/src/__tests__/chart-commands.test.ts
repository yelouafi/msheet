import { expect, it } from "vitest";
import { DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS } from "@msheet/core/protection";
import { createWorkbookRuntime, loadWorkbookRuntime, type ChartDefinition } from "../index";
const sheetId = "sheet-1";
const range = {start: {row: 0, col: 0}, end: {row: 3, col: 1}};
const definition = (): ChartDefinition => ({sheetId, name: "Sales chart", zIndex: 1,
  anchor: {cell: {row: 0, col: 3}, offsetX: 0, offsetY: 0, width: 300, height: 200},
  chart: {type: "column", title: " Sales ", showLegend: false,
    source: {kind: "range", sheetId, range, orientation: "columns"},
    axes: {primaryValue: {minimum: 0, maximum: 100}}, style: {palette: ["#112233"]}}});
const create = () => createWorkbookRuntime({rows: 10, cols: 10}, () => {});

it("owns complete chart definitions with exact replacement, history and reload", async () => {
  const runtime = create();
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "=2+3"}]});
  const before = runtime.snapshot().document(), input = definition();
  const pending = runtime.execute({kind: "chart.create", definition: input});
  input.chart!.title = "Mutated"; input.chart!.axes!.primaryValue!.maximum = 200;
  expect((await pending).status).toBe("committed");
  const created = runtime.snapshot().document();
  expect(created.sheetObjects["object-1"]).toEqual({...definition(), id: "object-1", kind: "chart"});
  expect(created.results.cells).toEqual(before.results.cells);
  expect(created.results.formulaEvaluations).toEqual(before.results.formulaEvaluations);
  const replacement = {...definition(), chart: {type: "line" as const, showTitle: false}};
  const updated = await runtime.execute({kind: "chart.update", objectId: "object-1", definition: replacement});
  expect(updated.status).toBe("committed");
  const after = runtime.snapshot().document();
  expect(after.sheetObjects["object-1"]).toEqual({...replacement, id: "object-1", kind: "chart"});
  expect((await runtime.execute({kind: "chart.update", objectId: "object-1", definition: replacement})).status).toBe("unchanged");
  if (updated.status !== "committed") throw new Error("Expected update");
  await runtime.restore(updated.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(created);
  await runtime.restore(updated.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
  const loaded = loadWorkbookRuntime(after, {}, () => {}); expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw new Error("Expected load");
  await loaded.runtime.execute({kind: "chart.create", definition: definition()});
  expect(loaded.runtime.snapshot().document().sheetObjects["object-2"]).toBeDefined();
  const deleted = await runtime.execute({kind: "chart.delete", objectIds: ["object-1", "object-1"]});
  expect(deleted.status).toBe("committed"); expect(runtime.snapshot().document().sheetObjects).toEqual({});
  if (deleted.status !== "committed") throw new Error("Expected delete");
  await runtime.restore(deleted.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(after);
});

it("resolves sources against preceding batch members and severs removed table sources", async () => {
  const runtime = create();
  expect((await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "table.create", sheetId, start: range.start, end: range.end},
    {kind: "chart.create", definition: {...definition(), chart: {source: {kind: "table", tableId: "table-1", orientation: "columns"}}}},
  ]})).status).toBe("committed");
  const before = runtime.snapshot().document();
  expect(before.sheetObjects["object-1"].chart?.source).toMatchObject({kind: "table", tableId: "table-1"});
  const deletion = await runtime.execute({kind: "table.delete", tableIds: ["table-1"]});
  expect(deletion.status).toBe("committed");
  expect(runtime.snapshot().document().sheetObjects["object-1"].chart?.source).toBeUndefined();
  expect(loadWorkbookRuntime(runtime.snapshot().document(), {}, () => {}).status).toBe("loaded");
  if (deletion.status !== "committed") throw new Error("Expected deletion");
  await runtime.restore(deletion.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
  const snapshot = runtime.snapshot();
  expect(await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "table.delete", tableIds: ["table-1"]},
    {kind: "chart.update", objectId: "object-1", definition: {...definition(), chart: {source: {kind: "table", tableId: "table-1", orientation: "columns"}}}},
  ]})).toMatchObject({status: "rejected", code: "invalidChart"});
  expect(runtime.snapshot()).toBe(snapshot);
});

it("rejects invalid sources and mixed payloads without consuming identities or publishing", async () => {
  const runtime = create(), before = runtime.snapshot(); let publications = 0;
  runtime.subscribe(() => publications++);
  for (const invalid of [
    {...definition(), image: {contentType: "image/png", data: "AQ=="}},
    {...definition(), chart: {source: {kind: "table", tableId: "missing", orientation: "columns"}}},
    {...definition(), chart: {source: {kind: "namedRange", name: "missing", orientation: "columns"}}},
    {...definition(), chart: {pivotChart: true, source: {kind: "pivotTableResult", pivotTableId: "missing", orientation: "columns"}}},
    {...definition(), chart: {axes: {primaryValue: {maximum: Infinity}}}},
  ]) {
    expect(await runtime.execute({kind: "chart.create", definition: invalid as ChartDefinition})).toMatchObject({status: "rejected", code: "invalidChart"});
    expect(runtime.snapshot()).toBe(before);
  }
  expect(publications).toBe(0);
  expect((await runtime.execute({kind: "chart.create", definition: definition()})).status).toBe("committed");
  expect(runtime.snapshot().document().sheetObjects["object-1"]).toBeDefined();
  const snapshot = runtime.snapshot();
  expect(await runtime.execute({kind: "image.delete", objectIds: ["object-1"]})).toMatchObject({status: "rejected", code: "invalidImage"});
  expect(runtime.snapshot()).toBe(snapshot);
  expect((await runtime.execute({kind: "chart.delete", objectIds: []})).status).toBe("unchanged");
  const limited = createWorkbookRuntime({calculationLimits: {maxMaterializedCells: 2}}, () => {}), initial = limited.snapshot();
  expect(await limited.execute({kind: "chart.create", definition: definition()})).toMatchObject({status: "rejected", code: "calculationLimit"});
  expect(limited.snapshot()).toBe(initial);
});

it("checks both owners on chart moves and allows protected-sheet edits only with object permission", async () => {
  const runtime = create();
  await runtime.execute({kind: "sheet.create", name: "Destination"});
  await runtime.execute({kind: "chart.create", definition: definition()});
  const protect = (sheetId: string, editObjects = false) => ({kind: "sheet.protect" as const, sheetId,
    definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, editObjects}}});
  const move = {kind: "chart.update" as const, objectId: "object-1", definition: {...definition(), sheetId: "sheet-2"}};
  await runtime.execute(protect(sheetId));
  expect(await runtime.execute(move)).toMatchObject({status: "rejected", code: "worksheetProtected"});
  expect(await runtime.execute({kind: "chart.delete", objectIds: ["object-1"]})).toMatchObject({status: "rejected", code: "worksheetProtected"});
  await runtime.execute({kind: "sheet.unprotect", sheetId}); await runtime.execute(protect("sheet-2"));
  expect(await runtime.execute(move)).toMatchObject({status: "rejected", code: "worksheetProtected"});
  await runtime.execute({kind: "sheet.unprotect", sheetId: "sheet-2"}); await runtime.execute(protect("sheet-2", true));
  expect((await runtime.execute(move)).status).toBe("committed");
  expect(runtime.snapshot().document().sheetObjects["object-1"].sheetId).toBe("sheet-2");
});
