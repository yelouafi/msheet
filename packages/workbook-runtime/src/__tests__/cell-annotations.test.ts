import { expect, it } from "vitest";
import { createWorkbookRuntime, loadWorkbookRuntime, type CellAnnotationWrite } from "../index";
const sheetId = "sheet-1";
const create = () => createWorkbookRuntime({rows: 10, cols: 10}, () => {});
const annotate = (writes: readonly CellAnnotationWrite[]) => ({kind: "cells.annotate" as const, sheetId, writes});

it("owns queued annotations while preserving cell content and supports exact history and reload", async () => {
  const runtime = create();
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "=2+3"}]});
  const before = runtime.snapshot(), note = {author: "A", text: "Original"};
  const pending = runtime.execute(annotate([{row: 0, col: 0, note, hyperlink: {kind: "external", target: "https://example.com"}}]));
  note.text = "Changed";
  const result = await pending;
  expect(result.status).toBe("committed");
  const doc = runtime.snapshot().document(), cell = doc.sheets[sheetId].cells.find(cell => cell.row === 0 && cell.col === 0)!;
  expect(cell.data).toMatchObject({content: {kind: "formula", formula: "=2+3"}, note: {text: "Original"}});
  expect(doc.results.cells).toEqual(before.document().results.cells);
  expect(doc.results.formulaEvaluations).toEqual(before.document().results.formulaEvaluations);
  const loaded = loadWorkbookRuntime(doc, {}, () => {});
  if (loaded.status !== "loaded" || result.status !== "committed") throw new Error("Expected load and commit");
  expect(loaded.runtime.snapshot().document()).toEqual(doc);
  await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
  await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(doc);
});

it("preserves omitted fields, clears explicit nulls and removes otherwise empty annotation cells", async () => {
  const runtime = create();
  const patch = {row: 1, col: 1, note: {author: "", text: "Note"}, hyperlink: {kind: "namedRange" as const, name: "Unresolved"}};
  await runtime.execute(annotate([patch]));
  const before = runtime.snapshot();
  expect((await runtime.execute(annotate([patch]))).status).toBe("unchanged"); expect(runtime.snapshot()).toBe(before);
  await runtime.execute(annotate([{row: 1, col: 1, note: null}]));
  expect(runtime.snapshot().document().sheets[sheetId].cells[0].data).toMatchObject({hyperlink: {name: "Unresolved"}});
  await runtime.execute(annotate([{row: 1, col: 1, hyperlink: null}]));
  expect(runtime.snapshot().document().sheets[sheetId].cells).toEqual([]);
  expect((await runtime.execute(annotate([{row: 1, col: 1, note: null}]))).status).toBe("unchanged");
});

it("discards earlier annotations when a later write is invalid and does not allow unrelated authored fields", async () => {
  const runtime = create(), before = runtime.snapshot(); let publications = 0; runtime.subscribe(() => publications++);
  for (const bad of [{row: 10, col: 0, note: {author: "", text: "X"}},
    {row: 0, col: 0, note: {text: "Missing author"}}, {row: 0, col: 0, input: "Injected"}]) {
    expect(await runtime.execute(annotate([{row: 1, col: 1, note: {author: "", text: "First"}}, bad as CellAnnotationWrite])))
      .toMatchObject({status: "rejected", code: "invalidCellAnnotation"});
    expect(runtime.snapshot()).toBe(before);
  }
  expect(publications).toBe(0);
});

it("validates and owns threaded comments with person/reply relationships", async () => {
  const runtime = create();
  const personId = "11111111-1111-4111-8111-111111111111", commentId = "22222222-2222-4222-8222-222222222222";
  const thread = {persons: [{id: personId, displayName: "Author"}], comments: [{id: commentId, personId, createdAt: "2026-01-01T00:00:00.000Z", text: "Comment"}]};
  expect((await runtime.execute(annotate([{row: 0, col: 0, commentThread: thread}]))).status).toBe("committed");
  const before = runtime.snapshot(); thread.comments[0].personId = "33333333-3333-4333-8333-333333333333";
  expect((await runtime.execute(annotate([{row: 0, col: 0, commentThread: thread}]))).status).toBe("rejected");
  expect(runtime.snapshot()).toBe(before);
  expect((await runtime.execute(annotate([{row: 0, col: 0, commentThread: null}]))).status).toBe("committed");
});

it("rejects annotation resource exhaustion before publishing any earlier edits", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10, calculationLimits: {maxMaterializedCells: 1}}, () => {});
  const before = runtime.snapshot(); let publications = 0; runtime.subscribe(() => publications++);
  expect(await runtime.execute(annotate([{row: 0, col: 0, note: {author: "", text: "First"}},
    {row: 1, col: 0, note: {author: "", text: "Second"}}]))).toMatchObject({status: "rejected", code: "calculationLimit"});
  expect(runtime.snapshot()).toBe(before); expect(publications).toBe(0);
});
