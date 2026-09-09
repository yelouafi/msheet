import { expect, it } from "vitest";
import { FORMULA_FUNCTION_PACK as aggregates } from "@msheet/formula-pack-aggregates";
import { DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS as defaults } from "@msheet/core/protection";
import { createWorkbookRuntime, loadWorkbookRuntime, type SingleWorkbookCommand } from "../index";
const sheetId = "sheet-1";
const group = (start: number, end: number, collapsed = false, axis: "row" | "column" = "row"): SingleWorkbookCommand => ({kind: "outline.create", sheetId, axis, start, end, collapsed});
async function fixture() {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10, formulaFunctionPacks: [aggregates]}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "3"}, {row: 1, col: 0, input: "7"}, {row: 2, col: 0, input: "11"}, {row: 0, col: 2, input: "=SUBTOTAL(109,A1:A3)"}]});
  return runtime;
}
const subtotal = (runtime: Awaited<ReturnType<typeof fixture>>) => runtime.snapshot().document().results.cells[sheetId].find(cell => cell.row === 0 && cell.col === 2)?.data.value;

it("creates nested outlines and recalculates collapse/expand effects in the same publication", async () => {
  const runtime = await fixture();
  await runtime.execute(group(0, 2)); await runtime.execute(group(1, 1, true));
  expect(subtotal(runtime)).toEqual({kind: "number", value: 14});
  const before = runtime.snapshot(); let seen: unknown; runtime.subscribe(() => {seen = subtotal(runtime);});
  const outcome = await runtime.execute({kind: "outline.setCollapsed", sheetId, axis: "row", groupId: "outline-1", collapsed: true});
  expect(outcome.status).toBe("committed"); expect(seen).toEqual({kind: "number", value: 0});
  if (outcome.status !== "committed") throw new Error("Expected commit");
  await runtime.restore(outcome.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
  expect((await runtime.execute({kind: "outline.setCollapsed", sheetId, axis: "row", groupId: "outline-1", collapsed: false})).status).toBe("unchanged");
  await runtime.execute({kind: "outline.remove", sheetId, axis: "row", groupIds: ["outline-2"]});
  expect(subtotal(runtime)).toEqual({kind: "number", value: 21});
});

it("rejects overlapping/duplicate geometry and restores provisional IDs after batch failure", async () => {
  const runtime = await fixture(); await runtime.execute(group(0, 2)); const before = runtime.snapshot();
  for (const command of [group(1, 3), group(0, 2), group(-1, 2), group(0, 10)]) {
    expect((await runtime.execute(command)).status).toBe("rejected"); expect(runtime.snapshot()).toBe(before);
  }
  expect((await runtime.execute({kind: "workbook.batch", commands: [group(4, 5), group(5, 6)]})).status).toBe("rejected");
  expect(runtime.snapshot()).toBe(before);
  await runtime.execute(group(4, 5));
  expect(runtime.snapshot().document().sheets[sheetId].rowGroups?.map(group => group.id)).toEqual(["outline-1", "outline-2"]);
});

it("keeps axis identities distinct across reload and does not remove another axis's group", async () => {
  const runtime = await fixture(); await runtime.execute(group(0, 2)); await runtime.execute(group(1, 3, true, "column"));
  expect(subtotal(runtime)).toEqual({kind: "number", value: 21});
  const doc = runtime.snapshot().document(), loaded = loadWorkbookRuntime(doc, {formulaFunctionPacks: [aggregates]}, () => {});
  if (loaded.status !== "loaded") throw new Error("Expected load");
  expect((await loaded.runtime.execute({kind: "outline.remove", sheetId, axis: "row", groupIds: ["outline-2"]})).status).toBe("rejected");
  await loaded.runtime.execute(group(5, 6));
  expect(loaded.runtime.snapshot().document().sheets[sheetId].rowGroups?.map(group => group.id)).toEqual(["outline-1", "outline-3"]);
});

it("preserves manual hiding and rejects protected outline edits", async () => {
  const runtime = await fixture(); await runtime.execute(group(1, 1, true));
  await runtime.execute({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 0, hidden: true}]});
  expect(subtotal(runtime)).toEqual({kind: "number", value: 11});
  await runtime.execute({kind: "outline.remove", sheetId, axis: "row", groupIds: ["outline-1"]});
  expect(subtotal(runtime)).toEqual({kind: "number", value: 18});
  await runtime.execute({kind: "sheet.protect", sheetId, definition: {permissions: {...defaults, formatRows: true}}});
  expect((await runtime.execute(group(1, 2))).status).toBe("rejected");
});

it("changes several collapsed groups in one recalculated publication and restores exactly", async () => {
  const runtime = await fixture(); await runtime.execute(group(0, 2)); await runtime.execute(group(1, 1, true));
  const before = runtime.snapshot(), seen: unknown[] = [];
  const stop = runtime.subscribe(() => seen.push(subtotal(runtime)));
  const command = {kind: "outline.setCollapsedMany" as const, sheetId, axis: "row" as const,
    writes: [{groupId: "outline-1", collapsed: true}, {groupId: "outline-2", collapsed: false}]};
  const pending = runtime.execute(command); command.writes[0].collapsed = false;
  const result = await pending; expect(result.status).toBe("committed"); if (result.status !== "committed") throw new Error("Expected commit");
  const after = runtime.snapshot(); expect(seen).toEqual([{kind: "number", value: 0}]); stop();
  expect(after.sheet(sheetId).rowGroups.map(group => group.collapsed)).toEqual([true, false]);
  await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
  await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after.document());
});

it("rejects invalid collapse writes atomically and recognizes net-zero updates", async () => {
  const runtime = await fixture(); await runtime.execute(group(0, 2)); const before = runtime.snapshot();
  const update = {kind: "outline.setCollapsedMany" as const, sheetId, axis: "row" as const};
  expect((await runtime.execute({...update, writes: [{groupId: "outline-1", collapsed: true}, {groupId: "missing", collapsed: true}]})).status).toBe("rejected");
  expect((await runtime.execute({...update, writes: [{groupId: "outline-1", collapsed: true}, {groupId: "outline-1", collapsed: false}]})).status).toBe("unchanged");
  expect(runtime.snapshot()).toBe(before);
  await runtime.execute({kind: "sheet.protect", sheetId, definition: {permissions: {...defaults, formatRows: true}}});
  const protectedSnapshot = runtime.snapshot();
  expect((await runtime.execute({...update, writes: [{groupId: "outline-1", collapsed: true}]})).status).toBe("rejected");
  expect(runtime.snapshot()).toBe(protectedSnapshot);
});
