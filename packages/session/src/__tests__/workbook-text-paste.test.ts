import { expect, it } from "vitest";
import { createWorkbookSession } from "../workbook-session";
import { DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS } from "@msheet/core/protection";
const sheetId = "sheet-1";
it("grows the grid with pasted data and restores the old extent on undo", async () => {
  const session = createWorkbookSession({rows: 1, cols: 1}, () => {});
  expect((await session.pasteText("1\t2\n3\t4")).status).toBe("committed");
  expect(session.snapshot().workbook.sheet(sheetId)).toMatchObject({rows: 2, columns: 2});
  expect(session.snapshot().selection.ranges[0].end).toEqual({row: 1, col: 1});
  await session.undo();
  expect(session.snapshot().workbook.sheet(sheetId)).toMatchObject({rows: 1, columns: 1});
  session.dispose();
});
it("interprets pasted numbers using settings from earlier queued commands", async () => {
  const session = createWorkbookSession({}, () => {});
  const settings = session.execute({kind: "workbook.setSettings", settings: {locale: "fr-FR", functionLanguage: "fr", decimalSeparator: ",", thousandsSeparator: " "}});
  const paste = session.pasteText("1,5\tVRAI");
  await settings;
  expect((await paste).status).toBe("committed");
  expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 0})?.value).toEqual({kind: "number", value: 1.5});
  expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 1})?.value).toBe(true);
  session.dispose();
});
it("rejects the entire paste for protected cells and validation failures", async () => {
  const session = createWorkbookSession({}, () => {});
  await session.execute({kind: "dataValidation.create", sheetId, definition: {
    ranges: [{start: {row: 0, col: 1}, end: {row: 0, col: 1}}], condition: {kind: "boolean"}, allowBlank: false, invalidBehavior: "reject",
  }});
  let before = session.snapshot();
  expect((await session.pasteText("first\tinvalid")).status).toBe("rejected");
  expect(session.snapshot().validationFeedback).toMatchObject({kind: "error", issue: {constraint: "boolean", row: 0, col: 1}});
  expect(session.snapshot()).toEqual({...before, validationFeedback: session.snapshot().validationFeedback});
  await session.execute({kind: "sheet.protect", sheetId, definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS}}});
  before = session.snapshot();
  expect((await session.pasteText("first\tTRUE")).status).toBe("rejected");
  expect(session.snapshot()).toBe(before);
  session.dispose();
});
it("commits a pasted formula batch whose formulas together exceed the evaluation count, since limits apply to each formula", async () => {
  const session = createWorkbookSession({calculationLimits: {maxFormulaEvaluations: 1}}, () => {});
  expect((await session.pasteText("=1\t=2")).status).toBe("committed");
  expect([session.snapshot().workbook.cell(sheetId, {row: 0, col: 0})?.value, session.snapshot().workbook.cell(sheetId, {row: 0, col: 1})?.value])
    .toEqual([{kind: "number", value: 1}, {kind: "number", value: 2}]);
  expect(session.snapshot().history.undoDepth).toBe(1);
  session.dispose();
});
it("pastes quoted text and formulas atomically, selecting the result with one undo step", async () => {
  const session = createWorkbookSession({}, () => {}), before = session.snapshot();
  expect((await session.pasteText('1\t=A1+1\n"two\nlines"\t""')).status).toBe("committed");
  const after = session.snapshot();
  expect(after.workbook.cell(sheetId, {row: 0, col: 1})?.value).toEqual({kind: "number", value: 2});
  expect(after.workbook.cell(sheetId, {row: 1, col: 0})?.value).toBe("two\nlines");
  expect(after.selection.ranges).toEqual([{start: {row: 0, col: 0}, end: {row: 1, col: 1}}]);
  expect(after.history.undoDepth).toBe(1);
  await session.undo();
  expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 0})).toEqual(before.workbook.cell(sheetId, {row: 0, col: 0}));
  await session.redo();
  expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 1})?.value).toEqual({kind: "number", value: 2});
  session.dispose();
});
it("uses captured coordinates and preserves navigation after submission", async () => {
  const session = createWorkbookSession({}, () => {});
  const pending = session.execute({kind: "session.pasteText", text: "first\tsecond"});
  session.navigate("down");
  expect((await pending).status).toBe("committed");
  expect(session.snapshot().selection.activeCell).toEqual({row: 1, col: 0});
  expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 0})?.value).toBe("first");
  session.dispose();
});
it("validates merges after earlier queued commands and leaves rejected pastes atomic", async () => {
  const session = createWorkbookSession({}, () => {});
  const merging = session.execute({kind: "cells.merge", sheetId, range: {start: {row: 0, col: 0}, end: {row: 0, col: 1}}, mode: "all", coveredContent: "reject"});
  const paste = session.pasteText("one\ttwo");
  await merging;
  expect(await paste).toMatchObject({status: "rejected", code: "mergedPasteTarget"});
  expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 0})).toBeUndefined();
  expect(session.snapshot().history.undoDepth).toBe(1);
  session.dispose();
});
it("selects unchanged pasted values without adding history and rejects oversized field counts", async () => {
  const session = createWorkbookSession({}, () => {});
  await session.pasteText("1\t2"); session.select(sheetId, {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}]});
  expect((await session.pasteText("1\t2")).status).toBe("unchanged");
  expect(session.snapshot().selection.ranges[0].end).toEqual({row: 0, col: 1});
  expect(session.snapshot().history.undoDepth).toBe(1);
  expect(await session.pasteText("\t".repeat(250_000))).toMatchObject({status: "rejected", code: "clipboardLimit"});
  expect(session.snapshot().history.undoDepth).toBe(1);
  session.dispose();
});
it("clears annotations only on written TSV fields and restores them on undo or rejection", async () => {
  const session = createWorkbookSession({rows: 8, cols: 8}, () => {});
  try {
    await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "old"}, {row: 1, col: 1, input: "trailing"}]});
    await session.execute({kind: "cells.annotate", sheetId, writes: [
      {row: 0, col: 0, note: {author: "Ada", text: "replace"}}, {row: 1, col: 1, note: {author: "Ada", text: "keep"}},
    ]});
    const before = session.snapshot();
    expect((await session.pasteText("new\tsecond\nshort")).status).toBe("committed");
    expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 0})?.note).toBeUndefined();
    expect(session.snapshot().workbook.cell(sheetId, {row: 1, col: 1})).toMatchObject({input: "trailing", note: {text: "keep"}});
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await session.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [{start: {row: 0, col: 1}, end: {row: 0, col: 1}}],
      condition: {kind: "boolean"}, allowBlank: false, invalidBehavior: "reject"}});
    const rejectedBefore = session.snapshot().workbook;
    expect((await session.pasteText("new\tbad")).status).toBe("rejected");
    expect(session.snapshot().workbook).toBe(rejectedBefore);
  } finally {session.dispose();}
});
it("does not require annotation permissions to paste into a plain editable protected cell", async () => {
  const session = createWorkbookSession({rows: 8, cols: 8}, () => {});
  try {
    await session.execute({kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {locked: false}}]});
    await session.execute({kind: "sheet.protect", sheetId, definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, editObjects: false, insertHyperlinks: false}}});
    expect((await session.pasteText("plain")).status).toBe("committed");
    expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 0})?.input).toBe("plain");
  } finally {session.dispose();}
});
