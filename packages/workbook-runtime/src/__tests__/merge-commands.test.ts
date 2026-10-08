import { expect, it } from "vitest";
import { createWorkbookRuntime, loadWorkbookRuntime, type SingleWorkbookCommand } from "../index";
const sheetId = "sheet-1", range = {start: {row: 0, col: 0}, end: {row: 1, col: 1}};
const merge = (coveredContent: "reject" | "discard" = "reject", mode: "all" | "horizontal" | "vertical" = "all"): SingleWorkbookCommand => ({kind: "cells.merge", sheetId, range, coveredContent, mode});
const create = () => createWorkbookRuntime({rows: 10, cols: 10}, () => {});

it("requires explicit discard, preserves the anchor, recalculates dependents and restores covered annotations", async () => {
  const runtime = create();
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Anchor"}, {row: 1, col: 1, input: "7"}, {row: 0, col: 3, input: "=B2+1"}]});
  await runtime.execute({kind: "cells.annotate", sheetId, writes: [{row: 1, col: 1, note: {author: "A", text: "Covered"}}]});
  const before = runtime.snapshot();
  expect((await runtime.execute(merge())).status).toBe("rejected"); expect(runtime.snapshot()).toBe(before);
  const outcome = await runtime.execute(merge("discard"));
  expect(outcome.status).toBe("committed");
  const doc = runtime.snapshot().document();
  expect(Object.values(doc.sheets[sheetId].merges)).toEqual([range]);
  expect(doc.sheets[sheetId].cells.find(cell => cell.row === 1 && cell.col === 1)).toBeUndefined();
  expect(doc.results.cells[sheetId].find(cell => cell.row === 0 && cell.col === 3)?.data.value).toEqual({kind: "number", value: 1});
  const loaded = loadWorkbookRuntime(doc, {}, () => {}); expect(loaded.status).toBe("loaded");
  if (outcome.status !== "committed") throw new Error("Expected commit");
  await runtime.restore(outcome.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
  await runtime.restore(outcome.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(doc);
});

it("supports horizontal/vertical targets, idempotence and unmerging through a covered cell", async () => {
  for (const mode of ["horizontal", "vertical"] as const) {
    const runtime = create(); expect((await runtime.execute(merge("reject", mode))).status).toBe("committed");
    expect(Object.keys(runtime.snapshot().document().sheets[sheetId].merges)).toHaveLength(2);
    expect((await runtime.execute(merge("reject", mode))).status).toBe("unchanged");
    expect((await runtime.execute({kind: "cells.unmerge", sheetId, range: {start: {row: 1, col: 1}, end: {row: 1, col: 1}}})).status).toBe("committed");
    expect(Object.keys(runtime.snapshot().document().sheets[sheetId].merges)).toHaveLength(1);
  }
});

it("rejects overlap, table and spill ownership conflicts and prevents writes to covered cells", async () => {
  const runtime = create(); await runtime.execute(merge());
  expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "Hidden"}]})).status).toBe("rejected");
  expect((await runtime.execute({kind: "cells.merge", sheetId, range: {start: {row: 1, col: 1}, end: {row: 2, col: 2}}, mode: "all", coveredContent: "discard"})).status).toBe("rejected");
  const table = create(); await table.execute({kind: "table.create", sheetId, start: range.start, end: range.end});
  expect((await table.execute(merge("discard"))).status).toBe("rejected");
  const spill = create(); await spill.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "={1,2;3,4}"}]});
  expect((await spill.execute(merge("discard"))).status).toBe("rejected");
});

it("rolls back a provisional merge on later failure and retries spill formulas when unmerged", async () => {
  const runtime = create(), before = runtime.snapshot();
  expect((await runtime.execute({kind: "workbook.batch", commands: [merge(), {kind: "cells.write", sheetId: "missing", writes: []}]})).status).toBe("rejected");
  expect(runtime.snapshot()).toBe(before);
  await runtime.execute(merge());
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "={1,2;3,4}"}]});
  const outcome = await runtime.execute({kind: "cells.unmerge", sheetId, range}); expect(outcome.status).toBe("committed");
  expect(runtime.snapshot().document().results.cells[sheetId].find(cell => cell.row === 1 && cell.col === 1)?.data.value).toEqual({kind: "number", value: 4});
});

it("bounds merge target allocation and rejects merge changes on protected sheets", async () => {
  const limited = createWorkbookRuntime({rows: 10, cols: 10, calculationLimits: {maxMaterializedCells: 1}}, () => {}), before = limited.snapshot();
  expect(await limited.execute(merge("discard", "horizontal"))).toMatchObject({status: "rejected", code: "calculationLimit"});
  expect(limited.snapshot()).toBe(before);
  const runtime = create(), doc = JSON.parse(JSON.stringify(runtime.snapshot().document()));
  const {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} = await import("@msheet/core/protection");
  doc.sheets[sheetId].protection = {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, formatCells: true}};
  const loaded = loadWorkbookRuntime(doc, {}, () => {}); if (loaded.status !== "loaded") throw new Error("Expected load");
  expect(await loaded.runtime.execute(merge())).toMatchObject({status: "rejected", code: "worksheetProtected"});
});
