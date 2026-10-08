import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type WorkbookRuntime} from "../index";
const sheetId = "sheet-1", cell = {row: 2, col: 1};
const create = () => createWorkbookRuntime({rows: 10, cols: 10}, () => {});
async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const before = runtime.snapshot().document(), result = await runtime.execute(command);
  expect(result.status, JSON.stringify(result)).toBe("committed");
  if (result.status !== "committed") throw Error(result.status);
  const after = runtime.snapshot().document();
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(loaded.status);
  expect(loaded.runtime.snapshot().document()).toEqual(after);
  await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
  await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
}
const write = (input: string) => ({kind: "cells.write" as const, sheetId, writes: [{...cell, input}]});

it("round-trips note author, text and owning content through JSON and runtime loading", async () => {
  const runtime = create(), note = {author: "Ada", text: "A plain note"};
  await commit(runtime, {kind: "workbook.batch", commands: [write("Cell content"),
    {kind: "cells.annotate", sheetId, writes: [{...cell, note}]}]});
  expect(runtime.snapshot().cell(sheetId, cell)).toMatchObject({input: "Cell content", note});
});

it("moves and deletes notes atomically with row insertion and deletion", async () => {
  const runtime = create(), note = {author: "Lin", text: "Moves with the cell"};
  await commit(runtime, {kind: "workbook.batch", commands: [write("Move me"),
    {kind: "cells.annotate", sheetId, writes: [{...cell, note}]}]});
  await commit(runtime, {kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "insert", index: 0, count: 1});
  expect(runtime.snapshot().cell(sheetId, {row: 3, col: 1})).toMatchObject({input: "Move me", note});
  expect(runtime.snapshot().cell(sheetId, cell)).toBeUndefined();
  await commit(runtime, {kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "delete", index: 3, count: 1});
  expect(runtime.snapshot().cell(sheetId, {row: 3, col: 1})).toBeUndefined();
});

it("sets, replaces and clears hyperlinks without losing content and treats repeated removal as unchanged", async () => {
  const runtime = create();
  await commit(runtime, write("Documentation"));
  for (const hyperlink of [{kind: "external", target: "https://example.com/docs", tooltip: "Open docs"},
    {kind: "range", sheetId, range: {start: {row: 2, col: 1}, end: {row: 3, col: 2}}}] as const) {
    await commit(runtime, {kind: "cells.annotate", sheetId, writes: [{...cell, hyperlink}]});
    expect(runtime.snapshot().cell(sheetId, cell)?.hyperlink).toEqual(hyperlink);
  }
  const clear = {kind: "cells.annotate" as const, sheetId, writes: [{...cell, hyperlink: null}]};
  await commit(runtime, clear);
  expect(runtime.snapshot().cell(sheetId, cell)).toMatchObject({input: "Documentation"});
  expect(runtime.snapshot().cell(sheetId, cell)?.hyperlink).toBeUndefined();
  const before = runtime.snapshot();
  expect((await runtime.execute(clear)).status).toBe("unchanged"); expect(runtime.snapshot()).toBe(before);
});

it("preserves links on content writes and atomically replaces or clears them in composed writes", async () => {
  const runtime = create(), hyperlink = {kind: "external" as const, target: "https://example.com/original"};
  await commit(runtime, {kind: "workbook.batch", commands: [write("Original"),
    {kind: "cells.annotate", sheetId, writes: [{...cell, hyperlink}]}]});
  await commit(runtime, write("Edited"));
  expect(runtime.snapshot().cell(sheetId, cell)).toMatchObject({input: "Edited", hyperlink});
  const replacement = {kind: "external" as const, target: "mailto:team@example.com"};
  await commit(runtime, {kind: "workbook.batch", commands: [write("Replaced"),
    {kind: "cells.annotate", sheetId, writes: [{...cell, hyperlink: replacement}]}]});
  expect(runtime.snapshot().cell(sheetId, cell)).toMatchObject({input: "Replaced", hyperlink: replacement});
  await commit(runtime, {kind: "workbook.batch", commands: [write("Unlinked"),
    {kind: "cells.annotate", sheetId, writes: [{...cell, hyperlink: null}]}]});
  expect(runtime.snapshot().cell(sheetId, cell)?.input).toBe("Unlinked");
  expect(runtime.snapshot().cell(sheetId, cell)?.hyperlink).toBeUndefined();
});

it("round-trips hyperlink target and display metadata alongside separate cell content", async () => {
  const runtime = create(), hyperlink = {kind: "external" as const, target: "https://example.com/path",
    location: "section-2", tooltip: "Open example", display: "Separate display metadata"};
  await commit(runtime, {kind: "workbook.batch", commands: [write("Cell text"),
    {kind: "cells.annotate", sheetId, writes: [{...cell, hyperlink}]}]});
  expect(runtime.snapshot().cell(sheetId, cell)).toMatchObject({input: "Cell text", hyperlink});
});

it("rewrites cross-sheet range links and renamed targets, then removes fully deleted range links", async () => {
  const runtime = create(), targetSheetId = "sheet-2", namedCell = {row: 1, col: 0};
  await commit(runtime, {kind: "sheet.create", name: "Target"});
  await commit(runtime, {kind: "name.setRange", name: "Destination", sheetId: targetSheetId,
    start: {row: 2, col: 1}, end: {row: 3, col: 1}});
  await commit(runtime, {kind: "workbook.batch", commands: [write("Range target"),
    {kind: "cells.write", sheetId, writes: [{...namedCell, input: "Named target"}]},
    {kind: "cells.annotate", sheetId, writes: [
      {...cell, hyperlink: {kind: "range", sheetId: targetSheetId, range: {start: {row: 2, col: 1}, end: {row: 3, col: 1}}}},
      {...namedCell, hyperlink: {kind: "namedRange", name: "Destination"}},
    ]}]});
  await commit(runtime, {kind: "sheet.spliceAxis", sheetId: targetSheetId, axis: "row", operation: "insert", index: 0, count: 1});
  expect(runtime.snapshot().cell(sheetId, cell)?.hyperlink).toEqual({kind: "range", sheetId: targetSheetId,
    range: {start: {row: 3, col: 1}, end: {row: 4, col: 1}}});
  await commit(runtime, {kind: "name.rename", name: "Destination", newName: "RenamedDestination"});
  expect(runtime.snapshot().cell(sheetId, namedCell)?.hyperlink).toMatchObject({kind: "namedRange", name: "RenamedDestination"});
  await commit(runtime, {kind: "sheet.spliceAxis", sheetId: targetSheetId, axis: "row", operation: "delete", index: 3, count: 2});
  expect(runtime.snapshot().cell(sheetId, cell)?.hyperlink).toBeUndefined();
  expect(runtime.snapshot().cell(sheetId, cell)?.input).toBe("Range target");
});
