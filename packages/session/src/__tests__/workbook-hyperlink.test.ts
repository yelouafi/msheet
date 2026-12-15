import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookHyperlinkReadModel, getWorkbookHyperlinkDestination} from "../workbook-hyperlink";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
import type {WorkbookCommand} from "@msheet/workbook-runtime";
const sheetId = "sheet-1", cell = {row: 0, col: 0};
const draft = {targetKind: "url" as const, sheetId, targetText: "example.com", displayText: "Visit", tooltip: "Website"};

it.each(["global", "local"] as const)("keeps navigation and metadata edits on the original name after a %s capture", async direction => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  const scope = {kind: "worksheet" as const, sheetId}, sourceName = direction === "global" ? "Place" : "Target";
  for (const command of [
    {kind: "cells.write", sheetId, writes: [{...cell, input: "Go"}]},
    {kind: "name.setRange", name: sourceName, sheetId, start: {row: 1, col: 2}},
    {kind: "name.setRange", name: direction === "global" ? "Target" : "Place", sheetId, start: {row: 3, col: 4}, scope},
    {kind: "cells.annotate", sheetId, writes: [{...cell, hyperlink: {kind: "namedRange", name: sourceName}}]},
    {kind: "name.rename", name: "Place", newName: "Target", ...(direction === "local" ? {scope} : {})},
  ] satisfies WorkbookCommand[]) expect((await session.execute(command)).status).toBe("committed");
  expect(getWorkbookHyperlinkDestination(session.snapshot())).toMatchObject({ok: true, sheetId, selection: {activeCell: {row: 1, col: 2}}});
  let model = getWorkbookHyperlinkReadModel(session.snapshot());
  model = getWorkbookHyperlinkReadModel(session.snapshot(), {...model.draft, tooltip: "New tooltip"});
  expect((await session.execute(model.command!)).status).toBe("committed");
  expect(session.snapshot().workbook.cell(sheetId, cell)?.hyperlink).toMatchObject({scope: {kind: "workbook"}, tooltip: "New tooltip"});
  expect(getWorkbookHyperlinkDestination(session.snapshot())).toMatchObject({ok: true, selection: {activeCell: {row: 1, col: 2}}});
  expect((await session.execute({kind: "name.remove", name: "Target"})).status).toBe("committed");
  expect(getWorkbookHyperlinkDestination(session.snapshot())).toMatchObject({ok: false, code: "invalidReference"});
  expect(getWorkbookHyperlinkReadModel(session.snapshot()).errorCode).toBe("unknownName");
  session.dispose();
});

it("reports a deleted explicit local hyperlink scope without falling back or throwing", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.execute({kind: "cells.annotate", sheetId, writes: [{...cell, hyperlink: {kind: "namedRange", name: "Place", scope: {kind: "worksheet", sheetId: "missing"}}}]});
  expect(getWorkbookHyperlinkDestination(session.snapshot())).toEqual({ok: false, code: "unknownSheet"});
  session.dispose();
});
it("commits text and link together and preserves formulas when only the link changes", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  await session.execute({kind: "cells.write", sheetId, writes: [{...cell, input: "=1+2"}]});
  const before = session.snapshot().workbook.document();
  let model = getWorkbookHyperlinkReadModel(session.snapshot(), {...draft, displayText: "=1+2"});
  expect((await session.execute(model.command!)).status).toBe("committed");
  expect(session.snapshot().workbook.cell(sheetId, cell)).toMatchObject({input: "=1+2", value: {kind: "number", value: 3}, hyperlink: {target: "https://example.com/"}});
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before);
  await session.redo();
  model = getWorkbookHyperlinkReadModel(session.snapshot(), draft);
  await session.execute(model.command!);
  expect(session.snapshot().workbook.cell(sheetId, cell)).toMatchObject({input: "Visit", hyperlink: {display: "Visit"}});
  await session.undo(); expect(session.snapshot().workbook.cell(sheetId, cell)?.input).toBe("=1+2");
  await session.execute(getWorkbookHyperlinkReadModel(session.snapshot()).removeCommand!);
  expect(session.snapshot().workbook.cell(sheetId, cell)?.hyperlink).toBeUndefined();
  expect(session.snapshot().workbook.cell(sheetId, cell)?.value).toEqual({kind: "number", value: 3});
  session.dispose();
});
it("rejects stale, displaced, editing, and protected edits without writing", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  const command = getWorkbookHyperlinkReadModel(session.snapshot(), draft).command!;
  await session.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "new"}]});
  expect(await session.execute(command)).toMatchObject({status: "rejected", code: "staleRevision"});
  const fresh = getWorkbookHyperlinkReadModel(session.snapshot(), draft).command!;
  session.navigate("right"); expect(await session.execute(fresh)).toMatchObject({status: "rejected", code: "notActiveCell"});
  session.navigate("left"); session.beginEdit("draft");
  expect(await session.execute(fresh)).toMatchObject({status: "rejected", code: "editing"}); session.cancelEdit();
  await session.execute({kind: "sheet.protect", sheetId, definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS}}});
  expect(getWorkbookHyperlinkReadModel(session.snapshot(), draft)).toMatchObject({enabled: false, command: null});
  expect(session.snapshot().workbook.cell(sheetId, cell)).toBeUndefined(); session.dispose();
});
it("validates destinations and keeps multiple range areas exact", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  for (const targetText of ["javascript:alert(1)", "file:///tmp/a", "data:text/plain,x", "https://exa\nmple.com"])
    expect(getWorkbookHyperlinkReadModel(session.snapshot(), {...draft, targetText}).command).toBeNull();
  expect(getWorkbookHyperlinkReadModel(session.snapshot(), {...draft, targetKind: "email", targetText: "bad"}).errorCode).toBe("invalidEmail");
  expect(getWorkbookHyperlinkReadModel(session.snapshot(), {...draft, targetKind: "range", targetText: "A:A"}).errorCode).toBe("wholeAxisUnsupported");
  expect(getWorkbookHyperlinkReadModel(session.snapshot(), {...draft, targetKind: "namedRange", targetText: "Missing"}).errorCode).toBe("unknownName");
  await session.execute(getWorkbookHyperlinkReadModel(session.snapshot(), {...draft, targetKind: "range", targetText: "B2,C4:D5"}).command!);
  const destination = getWorkbookHyperlinkDestination(session.snapshot());
  expect(destination).toMatchObject({ok: true, kind: "internal", sheetId, selection: {ranges: [
    {start: {row: 1, col: 1}, end: {row: 1, col: 1}}, {start: {row: 3, col: 2}, end: {row: 4, col: 3}},
  ]}});
  expect(getWorkbookHyperlinkReadModel(session.snapshot()).draft.targetText).toBe("B2,C4:D5");
  await session.execute(getWorkbookHyperlinkReadModel(session.snapshot(), {...draft, targetKind: "email", targetText: "user@example.com"}).command!);
  expect(getWorkbookHyperlinkDestination(session.snapshot())).toEqual({ok: true, kind: "external", url: "mailto:user@example.com"});
  await session.execute({kind: "cells.annotate", sheetId, writes: [{...cell, hyperlink: {kind: "external", target: "javascript:alert(1)"}}]});
  expect(getWorkbookHyperlinkDestination(session.snapshot())).toEqual({ok: false, code: "unsafeProtocol"});
  session.dispose();
});
it("does not leave annotations behind when text violates validation", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  await session.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [{start: cell, end: cell}], allowBlank: true,
    invalidBehavior: "reject", condition: {kind: "list", source: {kind: "literal", values: ["Allowed"]}}}});
  const before = session.snapshot().workbook.document();
  expect((await session.execute(getWorkbookHyperlinkReadModel(session.snapshot(), draft).command!)).status).toBe("rejected");
  expect(session.snapshot().workbook.document()).toEqual(before); session.dispose();
});
it("authors literal labels, resolves named targets, and rechecks hyperlink protection permission", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  await session.execute({kind: "name.setRange", name: "Target", sheetId, start: {row: 2, col: 2}, end: {row: 3, col: 3}});
  await session.execute(getWorkbookHyperlinkReadModel(session.snapshot(), {...draft, displayText: "=1+2", targetKind: "namedRange", targetText: "Target"}).command!);
  expect(session.snapshot().workbook.cell(sheetId, cell)?.value).toBe("=1+2");
  expect(getWorkbookHyperlinkDestination(session.snapshot())).toMatchObject({ok: true, kind: "internal", selection: {activeCell: {row: 2, col: 2}}});
  await session.execute({kind: "cells.format", sheetId, writes: [{...cell, format: {locked: false}}]});
  await session.execute({kind: "sheet.protect", sheetId, definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, insertHyperlinks: false}}});
  expect(getWorkbookHyperlinkReadModel(session.snapshot(), draft).enabled).toBe(false);
  expect(getWorkbookHyperlinkDestination(session.snapshot()).ok).toBe(true);
  session.dispose();
});

it("resolves a pointer target independently of selection and rejects invalid coordinates", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, error => {throw error;});
  try {
    await session.execute({kind: "cells.annotate", sheetId, writes: [{row: 2, col: 2, hyperlink: {kind: "external", target: "https://example.com/docs"}}]});
    await session.execute({kind: "cells.merge", sheetId, range: {start: {row: 2, col: 2}, end: {row: 2, col: 3}}, mode: "all", coveredContent: "reject"});
    const before = session.snapshot();
    expect(getWorkbookHyperlinkDestination(before, {sheetId, cell: {row: 2, col: 3}})).toEqual({ok: true, kind: "external", url: "https://example.com/docs"});
    expect(getWorkbookHyperlinkDestination(before)).toEqual({ok: false, code: "noHyperlink"});
    for (const cell of [{row: -1, col: 0}, {row: 20, col: 0}, {row: 0, col: 10}, {row: 0.5, col: 0}, {row: NaN, col: 0}])
      expect(getWorkbookHyperlinkDestination(before, {sheetId, cell})).toEqual({ok: false, code: "invalidReference"});
    expect(getWorkbookHyperlinkDestination(before, {sheetId: "missing", cell})).toEqual({ok: false, code: "unknownSheet"});
    expect(session.snapshot()).toBe(before);
  } finally {session.dispose();}
});
