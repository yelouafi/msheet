import {expect, it} from "vitest";
import {getNamedRangeStorageKey} from "@msheet/core/named-ranges";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookNamedRangeManagerReadModel} from "../workbook-named-range-manager";

const scope = {kind: "workbook" as const}, sheetId = "sheet-1";
const key = getNamedRangeStorageKey;

it("creates, renames, edits comments and removes names in exact session history steps", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.pasteText("4"); await session.clearHistory();
  expect(await session.dispatchNamedRangeCommand({kind: "createNamedRange", name: "Amount", scope, reference: "A1", comment: "Original"})).toEqual({ok: true, id: key("Amount")});
  expect((await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input: "=Amount*2"}]})).status).toBe("committed");
  await session.clearHistory();
  const before = session.snapshot().workbook.document();
  expect(await session.dispatchNamedRangeCommand({kind: "updateNamedRange", id: key("Amount"), name: "Price", scope,
    reference: "='Sheet1'!$A$1", comment: "Updated"})).toEqual({ok: true, id: key("Price")});
  const after = session.snapshot().workbook.document();
  expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 1})).toMatchObject({input: "=Price*2", value: {kind: "number", value: 8}});
  expect(session.snapshot().workbook.namedRanges[key("Price")].comment).toBe("Updated");
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before);
  await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after);
  expect(await session.dispatchNamedRangeCommand({kind: "deleteNamedRanges", ids: [key("Price"), key("Price")]})).toEqual({ok: true});
  expect(session.snapshot().workbook.namedRanges[key("Price")]).toBeUndefined();
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(after);
  session.dispose();
});

it("retains formula history and the authoring cell through comment-only edits", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  expect(await session.dispatchNamedRangeCommand({kind: "createNamedRange", name: "Relative", scope, reference: "=B1+1"})).toMatchObject({ok: true});
  await session.execute({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "insert", index: 1, count: 1});
  const original = session.snapshot().workbook.namedRanges[key("Relative")];
  session.goTo("D5");
  expect(await session.dispatchNamedRangeCommand({kind: "updateNamedRange", id: key("Relative"), name: "Relative", scope,
    reference: original.refersTo!, comment: "Keep history"})).toMatchObject({ok: true});
  const updated = session.snapshot().workbook.namedRanges[key("Relative")];
  expect(updated).toEqual({...original, comment: "Keep history"});
  expect(session.snapshot().selection.activeCell).toEqual({row: 4, col: 3});
  session.dispose();
});

it("rejects stale queued edits, editing mode, bad scopes and invalid bulk deletion atomically", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.dispatchNamedRangeCommand({kind: "createNamedRange", name: "Amount", scope, reference: "A1"});
  const current = session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "7"}]});
  const queued = session.dispatchNamedRangeCommand({kind: "updateNamedRange", id: key("Amount"), name: "New", scope, reference: "B1"});
  await current; expect(await queued).toMatchObject({ok: false, code: "staleRevision"});
  expect(session.snapshot().workbook.namedRanges[key("Amount")]).toBeDefined();
  const before = session.snapshot().workbook.document();
  expect(await session.dispatchNamedRangeCommand({kind: "deleteNamedRanges", ids: [key("Amount"), "missing"]})).toEqual({ok: false, code: "notFound"});
  expect(await session.dispatchNamedRangeCommand({kind: "updateNamedRange", id: key("Amount"), name: "Amount", reference: "A1", scope: {kind: "worksheet", sheetId}})).toEqual({ok: false, code: "scopeChangeNotAllowed"});
  session.beginEdit("draft");
  expect(await session.dispatchNamedRangeCommand({kind: "deleteNamedRange", id: key("Amount")})).toEqual({ok: false, code: "editingUnavailable"});
  expect(session.snapshot().workbook.document()).toEqual(before);
  session.dispose();
});

it("navigates using the exact local name identity and exposes invalid definitions as errors", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.dispatchNamedRangeCommand({kind: "createNamedRange", name: "Place", scope, reference: "A1"});
  const local = {kind: "worksheet" as const, sheetId};
  await session.dispatchNamedRangeCommand({kind: "createNamedRange", name: "Place", scope: local, reference: "C3:D4"});
  expect(await session.dispatchNamedRangeCommand({kind: "navigateToNamedRange", id: key("Place", local)})).toMatchObject({ok: true});
  expect(session.snapshot().selection.ranges).toEqual([{start: {row: 2, col: 2}, end: {row: 3, col: 3}}]);
  expect(await session.dispatchNamedRangeCommand({kind: "createNamedRange", name: "Broken", scope, reference: "=1+"})).toEqual({ok: false, code: "invalidReference"});
  expect(getWorkbookNamedRangeManagerReadModel(session.snapshot()).items).toHaveLength(2);
  session.dispose();
});

it("captures the authoring cell without undoing navigation during a queued creation", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  session.goTo("B2");
  const created = session.dispatchNamedRangeCommand({kind: "createNamedRange", name: "Relative", scope, reference: "=C2+1"});
  session.goTo("D5");
  expect(await created).toMatchObject({ok: true});
  expect(session.snapshot().workbook.namedRanges[key("Relative")].baseCell).toEqual({row: 1, col: 1});
  expect(session.snapshot().selection.activeCell).toEqual({row: 4, col: 3});
  session.dispose();
});

it("checks the revision of an open draft and returns the committed revision for subsequent edits", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  const revision = session.snapshot().workbook.revision;
  const command = {kind: "createNamedRange" as const, name: "Amount", scope, reference: "A1"};
  await session.pasteText("7");
  expect(await session.dispatchNamedRangeCommand(command, revision)).toEqual({ok: false, code: "staleRevision"});
  const created = await session.dispatchNamedRangeCommand(command, session.snapshot().workbook.revision);
  expect(created).toEqual({ok: true, id: key("Amount"), revision: session.snapshot().workbook.revision});
  if (!created.ok) throw Error(created.code);
  expect(await session.dispatchNamedRangeCommand({kind: "updateNamedRange", id: key("Amount"), name: "Amount", scope,
    reference: "='Sheet1'!$A$1", comment: "Second edit"}, created.revision)).toMatchObject({ok: true});
  session.dispose();
});

it("restores the manager's picked-from selection within fixed bounds after axis deletion or sheet removal", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  const pick = {targetId: "named-range-reference", mode: "range", allowMultiple: false, sheetPolicy: "any", ownerSheetId: sheetId, style: "absolute"} as const;
  session.goTo("I9:J10");
  const saved = session.snapshot().selection;
  expect(session.beginReferencePick(pick)).toBe(true);
  session.goTo("A1");
  await session.execute({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "delete", index: 5, count: 5});
  expect(session.cancelReferencePick()).toBe(true);
  expect(session.snapshot().selection.ranges).toEqual(saved.ranges);
  expect(session.snapshot().workbook.sheet(sheetId)).toMatchObject({rows: 10, columns: 10});
  expect(session.beginReferencePick(pick)).toBe(true);
  await session.execute({kind: "sheet.create", name: "Other"});
  await session.execute({kind: "sheet.delete", sheetId});
  expect(session.cancelReferencePick()).toBe(true);
  expect(session.snapshot()).toMatchObject({activeSheetId: "sheet-2", referencePick: null});
  session.dispose();
});
