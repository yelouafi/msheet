import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";

it("preserves a global name through local capture without a workbook label", async () => {
  const runtime = createWorkbookRuntime({}, () => {});
  for (const command of [
    {kind: "name.setFormula", name: "Rate", sheetId: "sheet-1", baseCell: {row: 0, col: 0}, refersTo: "=2"},
    {kind: "name.setFormula", name: "Tax", sheetId: "sheet-1", baseCell: {row: 0, col: 0}, refersTo: "=7", scope: {kind: "worksheet", sheetId: "sheet-1"}},
    {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=Rate"}]},
  ] satisfies WorkbookCommand[]) expect((await runtime.execute(command)).status).toBe("committed");
  const before = runtime.snapshot().document();
  const renamed = await runtime.execute({kind: "name.rename", name: "Rate", newName: "Tax"});
  expect(renamed.status).toBe("committed");
  expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 0})?.input).toBe("=[0]!Tax");
  expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 2});
  const after = runtime.snapshot().document();
  const loaded = loadWorkbookRuntime(after, {}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded" || renamed.status !== "committed") throw Error("Expected rename and load");
  expect(loaded.runtime.snapshot().document()).toEqual(after);
  await runtime.restore(renamed.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
  await runtime.restore(renamed.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
});

it("moves a global reference into a locally shadowing sheet and retains its scope after reload", async () => {
  const runtime = createWorkbookRuntime({}, () => {}), cell = {row: 0, col: 0};
  for (const command of [
    {kind: "sheet.create", name: "Target"},
    {kind: "name.setFormula", name: "Tax", sheetId: "sheet-1", baseCell: cell, refersTo: "=2"},
    {kind: "name.setFormula", name: "Tax", sheetId: "sheet-2", baseCell: cell, refersTo: "=7", scope: {kind: "worksheet", sheetId: "sheet-2"}},
    {kind: "cells.write", sheetId: "sheet-1", writes: [{...cell, input: "=Tax"}]},
  ] satisfies WorkbookCommand[]) expect((await runtime.execute(command)).status).toBe("committed");
  const before = runtime.snapshot().document();
  const moved = await runtime.execute({kind: "range.move", sourceSheetId: "sheet-1", sourceRange: {start: cell, end: cell},
    targetSheetId: "sheet-2", targetStart: cell});
  expect(moved.status, JSON.stringify(moved)).toBe("committed");
  if (moved.status !== "committed") throw Error(moved.status);
  expect(runtime.snapshot().cell("sheet-2", cell)).toMatchObject({input: "=[0]!Tax", value: {kind: "number", value: 2}});
  const after = runtime.snapshot().document();
  await runtime.restore(moved.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
  await runtime.restore(moved.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
  const loaded = loadWorkbookRuntime(after, {}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(loaded.status);
  expect((await loaded.runtime.execute({kind: "name.rename", name: "Tax", newName: "Rate"})).status).toBe("committed");
  expect(loaded.runtime.snapshot().cell("sheet-2", cell)).toMatchObject({input: "=[0]!Rate", value: {kind: "number", value: 2}});
});
