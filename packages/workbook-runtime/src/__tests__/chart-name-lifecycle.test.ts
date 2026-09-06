import { expect, it } from "vitest";
import { createWorkbookRuntime, loadWorkbookRuntime } from "../index";
const sheetId = "sheet-1", name = "Sales";
const rangeName = {kind: "name.setRange" as const, name, sheetId, start: {row: 0, col: 0}, end: {row: 2, col: 1}};
const chart = {kind: "chart.create" as const, definition: {sheetId, name: "Chart", zIndex: 0,
  anchor: {cell: {row: 0, col: 3}, offsetX: 0, offsetY: 0, width: 200, height: 100},
  chart: {title: "Preserved", source: {kind: "namedRange" as const, name, orientation: "columns" as const}}}};

it("severs a removed chart name source atomically and restores it through history", async () => {
  const runtime = createWorkbookRuntime({}, () => {});
  await runtime.execute(rangeName); expect((await runtime.execute(chart)).status).toBe("committed");
  const before = runtime.snapshot().document();
  const removed = await runtime.execute({kind: "name.remove", name}); expect(removed.status).toBe("committed");
  const after = runtime.snapshot().document();
  expect(after.sheetObjects["object-1"].chart).toEqual({title: "Preserved"});
  expect(loadWorkbookRuntime(after, {}, () => {}).status).toBe("loaded");
  if (removed.status !== "committed") throw new Error("Expected removal");
  await runtime.restore(removed.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
  await runtime.restore(removed.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
});

it("honors local scope and global fallback and rejects batches without publishing partial source changes", async () => {
  const runtime = createWorkbookRuntime({}, () => {}), scope = {kind: "worksheet" as const, sheetId};
  await runtime.execute(rangeName); await runtime.execute({...rangeName, scope}); await runtime.execute(chart);
  const object = runtime.snapshot().document().sheetObjects["object-1"];
  await runtime.execute({kind: "name.remove", name, scope});
  expect(runtime.snapshot().document().sheetObjects["object-1"]).toEqual(object);
  await runtime.execute({...rangeName, scope}); await runtime.execute({kind: "name.remove", name});
  expect(runtime.snapshot().document().sheetObjects["object-1"]).toEqual(object);
  const before = runtime.snapshot();
  const redefine = {kind: "name.setFormula" as const, name, sheetId, scope, baseCell: {row: 0, col: 0}, refersTo: "=42"};
  expect((await runtime.execute({kind: "workbook.batch", commands: [redefine, {kind: "chart.delete", objectIds: ["missing"]}]})).status).toBe("rejected");
  expect(runtime.snapshot()).toBe(before);
  expect((await runtime.execute(redefine)).status).toBe("committed");
  expect(runtime.snapshot().document().sheetObjects["object-1"].chart).toEqual({title: "Preserved"});
  expect(loadWorkbookRuntime(runtime.snapshot().document(), {}, () => {}).status).toBe("loaded");
});

it("retains a named chart source when a batch removes and recreates its valid target", async () => {
  const runtime = createWorkbookRuntime({}, () => {});
  await runtime.execute(rangeName); await runtime.execute(chart);
  const before = runtime.snapshot().document().sheetObjects["object-1"];
  expect((await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "name.remove", name}, {...rangeName, end: {row: 5, col: 1}},
  ]})).status).toBe("committed");
  expect(runtime.snapshot().document().sheetObjects["object-1"]).toEqual(before);
  expect(loadWorkbookRuntime(runtime.snapshot().document(), {}, () => {}).status).toBe("loaded");
});

it("reconciles a named source after sheet deletion and same-batch name retargeting", async () => {
  const runtime = createWorkbookRuntime({}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Kept"});
  await runtime.execute(rangeName);
  await runtime.execute({...chart, definition: {...chart.definition, sheetId: "sheet-2"}});
  const before = runtime.snapshot().document();
  const result = await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "sheet.delete", sheetId}, {...rangeName, sheetId: "sheet-2"},
  ]});
  expect(result.status).toBe("committed");
  const after = runtime.snapshot().document();
  expect(after.sheetObjects["object-1"]).toEqual(before.sheetObjects["object-1"]);
  expect(loadWorkbookRuntime(after, {}, () => {}).status).toBe("loaded");
  if (result.status !== "committed") throw new Error("Expected commit");
  await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
  const deletion = await runtime.execute({kind: "sheet.delete", sheetId});
  expect(deletion.status).toBe("committed");
  expect(runtime.snapshot().document().sheetObjects["object-1"].chart).toEqual({title: "Preserved"});
  expect(loadWorkbookRuntime(runtime.snapshot().document(), {}, () => {}).status).toBe("loaded");
});
