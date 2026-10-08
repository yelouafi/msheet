import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";
const sheetId = "sheet-1", cell = {row: 0, col: 0}, local = {kind: "worksheet" as const, sheetId};

it.each(["global", "local"] as const)("preserves named hyperlinks through a %s capture without a workbook qualifier", async direction => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  const sourceName = direction === "global" ? "Place" : "Target";
  for (const command of [
    {kind: "name.setRange", name: sourceName, sheetId, start: {row: 1, col: 2}},
    {kind: "name.setRange", name: direction === "global" ? "Target" : "Place", sheetId, start: {row: 3, col: 4}, scope: local},
    {kind: "cells.annotate", sheetId, writes: [{...cell, hyperlink: {kind: "namedRange", name: sourceName, tooltip: "Go", display: "Destination"}}]},
  ] satisfies WorkbookCommand[]) expect((await runtime.execute(command)).status).toBe("committed");
  const before = runtime.snapshot().document();
  const renamed = await runtime.execute({kind: "name.rename", name: "Place", newName: "Target", ...(direction === "local" ? {scope: local} : {})});
  expect(renamed.status, JSON.stringify(renamed)).toBe("committed");
  if (renamed.status !== "committed") throw Error(renamed.status);
  const after = runtime.snapshot().document();
  expect(runtime.snapshot().cell(sheetId, cell)?.hyperlink).toEqual({kind: "namedRange", name: "Target", scope: {kind: "workbook"}, tooltip: "Go", display: "Destination"});
  await runtime.restore(renamed.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
  await runtime.restore(renamed.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
  const loaded = loadWorkbookRuntime(after, {}, () => {});
  expect(loaded.status, JSON.stringify(loaded)).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(loaded.status);
  expect((await loaded.runtime.execute({kind: "name.rename", name: "Target", newName: "Destination"})).status).toBe("committed");
  expect(loaded.runtime.snapshot().cell(sheetId, cell)?.hyperlink).toMatchObject({name: "Destination", scope: {kind: "workbook"}});
});

it("copies explicit local hyperlink scope and retains broken target identity after deletion", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "name.setRange", name: "Place", sheetId, start: {row: 1, col: 1}, scope: local});
  await runtime.execute({kind: "cells.annotate", sheetId, writes: [{...cell, hyperlink: {kind: "namedRange", name: "Place", scope: local}}]});
  expect((await runtime.execute({kind: "sheet.duplicate", sheetId, beforeSheetId: null})).status).toBe("committed");
  expect(runtime.snapshot().cell("sheet-2", cell)?.hyperlink).toMatchObject({scope: {kind: "worksheet", sheetId: "sheet-2"}});
  expect((await runtime.execute({kind: "cells.annotate", sheetId: "sheet-2", writes: [{row: 2, col: 2, hyperlink: {kind: "namedRange", name: "Place", scope: local}}]})).status).toBe("committed");
  expect((await runtime.execute({kind: "sheet.delete", sheetId})).status).toBe("committed");
  expect(runtime.snapshot().cell("sheet-2", {row: 2, col: 2})?.hyperlink).toMatchObject({scope: local});
  expect(loadWorkbookRuntime(runtime.snapshot().document(), {}, () => {}).status).toBe("loaded");
});
