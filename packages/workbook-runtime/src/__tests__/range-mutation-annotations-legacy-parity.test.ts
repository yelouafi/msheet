import {expect, it, vi} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime, type WorkbookCommand, type CellAnnotationWrite} from "../index";
const sheetId = "sheet-1";
const create = () => createWorkbookRuntime({rows: 8, cols: 8}, () => {});
const thread = (label: string) => ({
  persons: [{id: "11111111-1111-4111-8111-111111111111", displayName: `${label} reviewer`}],
  comments: [{id: "22222222-2222-4222-8222-222222222222", personId: "11111111-1111-4111-8111-111111111111",
    createdAt: "2026-08-21T10:00:00.000Z", text: `${label} comment`}],
});
const annotations = (label: string) => ({hyperlink: {kind: "external" as const, target: `https://${label}`},
  note: {author: "Ada", text: `${label} note`}, commentThread: thread(label)});
const write = (row: number, input: string): Extract<WorkbookCommand, {kind: "cells.write"}> => ({kind: "cells.write", sheetId, writes: [{row, col: 0, input}]});
const annotate = (row: number, patch: Omit<CellAnnotationWrite, "row" | "col">): Extract<WorkbookCommand, {kind: "cells.annotate"}> =>
  ({kind: "cells.annotate", sheetId, writes: [{row, col: 0, ...patch}]});
const fill = (row: number, kind: "copy" | "series" = "copy"): WorkbookCommand => ({kind: "range.fill", sheetId,
  range: {start: {row, col: 0}, end: {row: row + 1, col: 0}},
  options: kind === "copy" ? {kind, direction: "down"} : {kind, direction: "down", seriesType: "number", step: 1}});
function metadata(runtime: WorkbookRuntime, row: number) {
  const cell = runtime.snapshot().document().sheets[sheetId].cells.find(cell => cell.row === row && cell.col === 0)?.data;
  return {hyperlink: cell?.hyperlink ?? null, note: cell?.note ?? null, commentThread: cell?.commentThread ?? null};
}
async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const result = await runtime.execute(command);
  expect(result.status, JSON.stringify(result)).toBe("committed");
  if (result.status !== "committed") throw Error(JSON.stringify(result));
  return result.commit;
}
async function history(runtime: WorkbookRuntime, result: Awaited<ReturnType<typeof commit>>) {
  expect((await runtime.restore(result.history, "undo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(result.before.document());
  expect((await runtime.restore(result.history, "redo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(result.after.document());
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(result.after.document())), {}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
  try {expect(loaded.runtime.snapshot().document()).toEqual(result.after.document());} finally {loaded.runtime.dispose();}
}
it("writeCells applies undefined/preserve, null/clear, and cloned metadata values", async () => {
  const runtime = create();
  try {
    await commit(runtime, {kind: "sheet.create", name: "Sheet2"});
    await commit(runtime, {kind: "workbook.batch", commands: [write(0, "original"), annotate(0, annotations("original"))]});
    const original = metadata(runtime, 0);
    const preserved = await commit(runtime, {kind: "workbook.batch", commands: [write(0, "preserved"), annotate(0, {
      hyperlink: undefined, note: undefined, commentThread: undefined})]});
    expect(metadata(runtime, 0)).toEqual(original);
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.input).toBe("preserved");
    await history(runtime, preserved);
    const hyperlink = {kind: "range" as const, sheetId: "sheet-2", range: {start: {row: 2, col: 2}, end: {row: 3, col: 3}}};
    const note = {author: "Grace", text: "replacement"}, commentThread = thread("replacement");
    const result = await commit(runtime, {kind: "workbook.batch", commands: [write(0, "replaced"), annotate(0, {hyperlink, note, commentThread})]});
    const replaced = metadata(runtime, 0);
    expect(replaced).toEqual({hyperlink, note, commentThread});
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.input).toBe("replaced");
    hyperlink.range.start.row = 7; note.text = "mutated";
    commentThread.persons[0].displayName = "mutated"; commentThread.comments[0].text = "mutated";
    expect(metadata(runtime, 0)).toEqual(replaced);
    await history(runtime, result);
    const cleared = await commit(runtime, {kind: "workbook.batch", commands: [write(0, "cleared"), annotate(0, {hyperlink: null, note: null, commentThread: null})]});
    expect(metadata(runtime, 0)).toEqual({hyperlink: null, note: null, commentThread: null});
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.input).toBe("cleared");
    await history(runtime, cleared);
  } finally {runtime.dispose();}
});
it("copy-fill metadata is deeply cloned and source absence clears stale destination metadata", async () => {
  const runtime = create();
  try {
    await commit(runtime, {kind: "sheet.create", name: "Sheet2"});
    const source = {...annotations("source"), hyperlink: {kind: "range" as const, sheetId: "sheet-2", range: {start: {row: 2, col: 2}, end: {row: 3, col: 3}}}};
    await commit(runtime, {kind: "workbook.batch", commands: [write(0, "source"), annotate(0, source), write(1, "destination")]});
    const result = await commit(runtime, fill(0)), copied = metadata(runtime, 1);
    expect(copied).toEqual({...source, commentThread: {...source.commentThread,
      comments: [{...source.commentThread.comments[0], id: "00000000-0000-4000-8000-000000000001"}]}});
    await history(runtime, result);
    // The immutable runtime has no mutable engine backdoor; mutate caller objects,
    // then replace the source through its public command and verify the destination.
    source.hyperlink.range.start.row = 7; source.note.text = "mutated";
    source.commentThread.persons[0].displayName = "mutated"; source.commentThread.comments[0].text = "mutated";
    await commit(runtime, annotate(0, source));
    expect(metadata(runtime, 1)).toEqual(copied);
    await commit(runtime, {kind: "workbook.batch", commands: [write(3, "plain source"), write(4, "annotated destination"), annotate(4, annotations("stale"))]});
    const cleared = await commit(runtime, fill(3));
    expect(metadata(runtime, 4)).toEqual({hyperlink: null, note: null, commentThread: null});
    expect(runtime.snapshot().cell(sheetId, {row: 4, col: 0})?.input).toBe("plain source");
    await history(runtime, cleared);
  } finally {runtime.dispose();}
});
it("copy-fill validation rejection rolls back rules and destination metadata", async () => {
  const runtime = create();
  try {
    await commit(runtime, {kind: "workbook.batch", commands: [write(0, "Blocked"), annotate(0, annotations("source")), write(1, "Destination"), annotate(1, annotations("destination"))]});
    await commit(runtime, {kind: "dataValidation.create", sheetId, definition: {
      ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}], allowBlank: false, invalidBehavior: "reject",
      condition: {kind: "list", source: {kind: "literal", values: ["Allowed"]}},
    }});
    const before = runtime.snapshot(), destination = metadata(runtime, 1), notify = vi.fn(), stop = runtime.subscribe(notify);
    try {
      expect(await runtime.execute(fill(0))).toMatchObject({status: "rejected"});
      expect(runtime.snapshot()).toBe(before); expect(runtime.snapshot().document()).toEqual(before.document());
      expect(metadata(runtime, 1)).toEqual(destination); expect(notify).not.toHaveBeenCalled();
    } finally {stop();}
  } finally {runtime.dispose();}
});
it("series fill keeps destination annotations instead of copying source annotations", async () => {
  const runtime = create();
  try {
    await commit(runtime, {kind: "workbook.batch", commands: [write(0, "1"), annotate(0, annotations("source")), write(1, "destination"), annotate(1, annotations("destination"))]});
    const before = metadata(runtime, 1), result = await commit(runtime, fill(0, "series"));
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 0})?.input).toBe("2");
    expect(metadata(runtime, 1)).toEqual(before); await history(runtime, result);
  } finally {runtime.dispose();}
});
