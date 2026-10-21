import {expect, it, vi} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, importWorkbookRangeDocument, type WorkbookRuntime, type WorkbookCommand} from "../index";
const sheetId = "sheet-1";
async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const before = runtime.snapshot(), result = await runtime.execute(command);
  expect(result.status, JSON.stringify(result)).toBe("committed");
  if (result.status !== "committed") throw Error(JSON.stringify(result));
  const after = runtime.snapshot();
  expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(before.document());
  expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(after.document());
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after.document())), {}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
  try {expect(loaded.runtime.snapshot().document()).toEqual(after.document());} finally {loaded.runtime.dispose();}
}
import type {AuthoredCell} from "../model/workbook";
import type {CellCommentThread} from "@msheet/core/types";
import {detachData} from "../internal/detach-data";
import type {Immutable} from "../internal/owned-data";
import {createCellTransferRecord} from "../features/cell-transfer-record";
const thread = {
  persons: [{id: "11111111-1111-4111-8111-111111111111", displayName: "Reviewer"}],
  comments: [{id: "22222222-2222-4222-8222-222222222222", personId: "11111111-1111-4111-8111-111111111111",
    createdAt: "2026-08-22T10:00:00.000Z", text: "Looks good"}],
};
function transfer(data: Immutable<AuthoredCell>, row: number, col: number): WorkbookCommand {
  // This fixture exercises explicit authored transfer writes. Copying a thread
  // allocates new IDs; author its exact metadata through the annotation command.
  const {commentThread, ...contentAndMetadata} = data;
  const source = importWorkbookRangeDocument({colorContext: {defaultTextColor: {kind: "theme", slot: "dk1"}}, range: {start: {row, col}, end: {row, col}}, sheet: {
    id: sheetId, name: "Sheet1", gridRows: 8, gridCols: 8, borderEdges: {}, cells: [{row, col, data: contentAndMetadata}],
  }});
  const paste = {kind: "range.paste" as const, source, targetSheetId: sheetId, targetStart: {row, col}};
  return commentThread ? {kind: "workbook.batch", commands: [paste,
    {kind: "cells.annotate", sheetId, writes: [{row, col, commentThread: detachData<CellCommentThread>(commentThread)}]}]} : paste;
}
it("uses the same transfer path for formulas and explicitly materialized cells", async () => {
  const runtime = createWorkbookRuntime({rows: 8, cols: 8}, () => {});
  try {
    await commit(runtime, {kind: "cells.edit", sheetId, row: 0, col: 0, input: "stale"});
    await commit(runtime, {kind: "cells.annotate", sheetId, writes: [{row: 0, col: 0, hyperlink: {kind: "external", target: "https://example.com/stale"}}]});
    const formula = createCellTransferRecord({operation: "copy", source: {content: {kind: "formula", formula: "=A2"},
      format: {bold: true}, note: {author: "Ada", text: "copied"}}, destination: undefined, content: {kind: "formula", formula: "=B2"}});
    await commit(runtime, transfer(formula, 0, 0));
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})).toMatchObject({input: "=B2", source: {kind: "formula"}, format: {bold: true}, note: {author: "Ada", text: "copied"}});
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.hyperlink).toBeUndefined();
    const content = {kind: "literal" as const, input: "generated", value: {kind: "number" as const, value: 99}, source: {kind: "number" as const, fractionDigits: 0, isPercent: false}};
    const materialized = createCellTransferRecord({operation: "copy", source: {content, commentThread: thread}, destination: undefined, content});
    await commit(runtime, transfer(materialized, 2, 2));
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 2})).toMatchObject({input: "generated", value: {kind: "number", value: 99},
      source: {kind: "number", fractionDigits: 0, isPercent: false}, commentThread: thread});
  } finally {runtime.dispose();}
});
it("clears every absent optional transfer field at the destination", async () => {
  const seed = createWorkbookRuntime({rows: 8, cols: 8}, () => {});
  try {
    await commit(seed, {kind: "cells.edit", sheetId, row: 1, col: 1, input: "stale"});
    await commit(seed, {kind: "cells.format", sheetId, writes: [{row: 1, col: 1, format: {bold: true}}]});
    await commit(seed, {kind: "cells.annotate", sheetId, writes: [{row: 1, col: 1, hyperlink: {kind: "external", target: "https://example.com/stale"}}]});
    const document = JSON.parse(JSON.stringify(seed.snapshot().document()));
    const data = document.sheets[sheetId].cells.find((cell: {row: number; col: number}) => cell.row === 1 && cell.col === 1).data;
    data.note = {author: "Ada", text: "stale"}; data.commentThread = thread;
    const loaded = loadWorkbookRuntime(document, {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {
      await commit(loaded.runtime, transfer({content: {kind: "literal", input: "plain", value: "plain", source: {kind: "text"}}}, 1, 1));
      expect(loaded.runtime.snapshot().cell(sheetId, {row: 1, col: 1})).toEqual({input: "plain", value: "plain", source: {kind: "text"}});
    } finally {loaded.runtime.dispose();}
  } finally {seed.dispose();}
});
it("validates the complete transfer candidate before publishing metadata", async () => {
  const runtime = createWorkbookRuntime({rows: 8, cols: 8}, () => {});
  try {
    await commit(runtime, {kind: "cells.edit", sheetId, row: 0, col: 0, input: "10"});
    await commit(runtime, {kind: "dataValidation.create", sheetId, definition: {ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}],
      condition: {kind: "number", mode: "wholeNumber", operator: "greaterThan", operand: {kind: "literal", value: 5}}, allowBlank: false, invalidBehavior: "reject"}});
    const before = runtime.snapshot(), listener = vi.fn(); runtime.subscribe(listener);
    // Cell transfer retains destination rules. Stage its metadata and input in
    // one command, so failed validation cannot publish the earlier annotation.
    expect(await runtime.execute({kind: "workbook.batch", commands: [
      {kind: "cells.annotate", sheetId, writes: [{row: 0, col: 0, note: {author: "Ada", text: "must not commit"}}]},
      {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "2"}]},
    ]}))
      .toMatchObject({status: "rejected", code: "dataValidation"});
    expect(runtime.snapshot()).toBe(before);
    expect(listener).not.toHaveBeenCalled();
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})).toMatchObject({input: "10"});
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.note).toBeUndefined();
  } finally {runtime.dispose();}
});
