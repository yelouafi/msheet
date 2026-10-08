import { expect, it } from "vitest";
import { DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS } from "@msheet/core/protection";
import { createWorkbookRuntime, loadWorkbookRuntime, type ImageDefinition } from "../index";
const sheetId = "sheet-1";
const definition = (): ImageDefinition => ({sheetId, name: "Picture", zIndex: 0,
  anchor: {cell: {row: 0, col: 0}, offsetX: 0, offsetY: 0, width: 100, height: 80},
  image: {contentType: "image/png", data: "AQ==", title: "Original", description: "Alt text"}});
const create = () => createWorkbookRuntime({rows: 10, cols: 10}, () => {});

it("owns queued image payloads and preserves formula results through replacement, history and reload", async () => {
  const runtime = create();
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "=2+3"}]});
  const before = runtime.snapshot(), input = definition();
  const pending = runtime.execute({kind: "image.create", definition: input});
  input.image.title = "Mutated"; input.anchor.cell.row = 9;
  const created = await pending; expect(created.status).toBe("committed");
  const doc = runtime.snapshot().document();
  expect(doc.sheetObjects["object-1"]).toEqual({...definition(), kind: "image", id: "object-1"});
  expect(doc.results.cells).toEqual(before.document().results.cells);
  expect(doc.results.formulaEvaluations).toEqual(before.document().results.formulaEvaluations);
  const replacement = definition(); replacement.image = {contentType: "image/jpeg", data: "Ag=="}; replacement.anchor.offsetX = -5;
  const updated = await runtime.execute({kind: "image.update", objectId: "object-1", definition: replacement});
  expect(updated.status).toBe("committed");
  const after = runtime.snapshot().document();
  expect(after.sheetObjects["object-1"]).toEqual({...replacement, id: "object-1", kind: "image"});
  expect((await runtime.execute({kind: "image.update", objectId: "object-1", definition: replacement})).status).toBe("unchanged");
  const loaded = loadWorkbookRuntime(after, {}, () => {}); expect(loaded.status).toBe("loaded");
  if (updated.status !== "committed" || loaded.status !== "loaded") throw new Error("Expected commit and load");
  await runtime.restore(updated.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(doc);
  await runtime.restore(updated.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
  expect((await loaded.runtime.execute({kind: "image.create", definition: definition()})).status).toBe("committed");
  expect(loaded.runtime.snapshot().document().sheetObjects["object-2"]).toBeDefined();
});

it("rolls back image identity allocation and deletion when a later batch member fails", async () => {
  const runtime = create(), before = runtime.snapshot(); let publications = 0;
  runtime.subscribe(() => publications++);
  expect(await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "image.create", definition: definition()}, {kind: "image.delete", objectIds: ["missing"]},
  ]})).toMatchObject({status: "rejected", code: "invalidImage"});
  expect(runtime.snapshot()).toBe(before); expect(publications).toBe(0);
  await runtime.execute({kind: "image.create", definition: definition()});
  const created = runtime.snapshot(); expect(created.document().sheetObjects["object-1"]).toBeDefined();
  expect((await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "image.delete", objectIds: ["object-1"]}, {kind: "image.create", definition: {...definition(), sheetId: "missing"}},
  ]})).status).toBe("rejected");
  expect(runtime.snapshot()).toBe(created);
  const deleted = await runtime.execute({kind: "image.delete", objectIds: ["object-1", "object-1"]});
  expect(deleted.status).toBe("committed"); expect(runtime.snapshot().document().sheetObjects).toEqual({});
  if (deleted.status !== "committed") throw new Error("Expected deletion");
  await runtime.restore(deleted.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(created.document());
  expect((await runtime.execute({kind: "image.delete", objectIds: []})).status).toBe("unchanged");
});

it("checks protection on both owners when moving images and supports permitted object edits", async () => {
  const runtime = create();
  await runtime.execute({kind: "sheet.create", name: "Destination"});
  await runtime.execute({kind: "image.create", definition: definition()});
  const protect = (sheetId: string, editObjects = false) => ({kind: "sheet.protect" as const, sheetId,
    definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, editObjects}}});
  const move = {kind: "image.update" as const, objectId: "object-1", definition: {...definition(), sheetId: "sheet-2"}};
  await runtime.execute(protect(sheetId));
  expect(await runtime.execute(move)).toMatchObject({status: "rejected", code: "worksheetProtected"});
  expect(await runtime.execute({kind: "image.delete", objectIds: ["object-1"]})).toMatchObject({status: "rejected", code: "worksheetProtected"});
  await runtime.execute({kind: "sheet.unprotect", sheetId}); await runtime.execute(protect("sheet-2"));
  expect(await runtime.execute(move)).toMatchObject({status: "rejected", code: "worksheetProtected"});
  await runtime.execute({kind: "sheet.unprotect", sheetId: "sheet-2"}); await runtime.execute(protect("sheet-2", true));
  expect((await runtime.execute(move)).status).toBe("committed");
  expect(runtime.snapshot().document().sheetObjects["object-1"].sheetId).toBe("sheet-2");
  expect((await runtime.execute({kind: "image.delete", objectIds: ["object-1"]})).status).toBe("committed");
});

it("rejects malformed geometry, payloads and injected ownership fields atomically, and enforces image byte budgets", async () => {
  const runtime = create(), before = runtime.snapshot();
  for (const invalid of [
    {...definition(), id: "injected"}, {...definition(), anchor: {...definition().anchor, width: 1}},
    {...definition(), image: {...definition().image, data: "AR=="}},
    {...definition(), image: {...definition().image, contentType: "image/svg+xml"}},
  ]) {
    expect(await runtime.execute({kind: "image.create", definition: invalid as ImageDefinition})).toMatchObject({status: "rejected", code: "invalidImage"});
    expect(runtime.snapshot()).toBe(before);
  }
  const limited = createWorkbookRuntime({calculationLimits: {maxCellReads: 3}}, () => {}), snapshot = limited.snapshot();
  expect(await limited.execute({kind: "image.create", definition: definition()})).toMatchObject({status: "rejected", code: "calculationLimit"});
  expect(limited.snapshot()).toBe(snapshot);
});
