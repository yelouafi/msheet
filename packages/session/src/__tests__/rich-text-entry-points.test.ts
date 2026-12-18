import {afterEach, expect, it} from "vitest";
import type {CellTextRun} from "@msheet/core/types";
import {createWorkbookSession, loadWorkbookSession, type WorkbookSession} from "../workbook-session";
import {getWorkbookTrimWhitespaceReadModel} from "../workbook-trim-whitespace";
import {getWorkbookTextToColumnsReadModel} from "../workbook-text-to-columns";
import {getWorkbookValidationControlReadModel} from "../workbook-validation-list";

const sheetId = "sheet-1", point = {row: 0, col: 0};
const first = [{text: "abc", font: {bold: true}}, {text: "def"}], last = [{text: "abc"}, {text: "def", font: {bold: true}}];
const sessions: WorkbookSession[] = [];
afterEach(() => {for (const session of sessions.splice(0)) session.dispose();});
async function fixture(input = "abcdef", runs: readonly CellTextRun[] = first) {
  const seed = createWorkbookSession({rows: 20, cols: 10}, () => {});
  await seed.execute({kind: "cells.write", sheetId, writes: [{...point, input}]});
  const document = JSON.parse(JSON.stringify(seed.snapshot().workbook.document())); seed.dispose();
  document.sheets[sheetId].cells[0].data.content.runs = runs;
  const loaded = loadWorkbookSession(document, {resultAgreement: "strict"}, () => {});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  sessions.push(loaded.session); return loaded.session;
}
const cell = (session: WorkbookSession, row = 0, col = 0) => session.snapshot().workbook.cell(sheetId, {row, col});
it.each(["cells.edit", "cells.editMany"] as const)("%s keeps identical rich text without promotion", async kind => {
  const session = await fixture(); const before = session.snapshot().workbook.document();
  const result = await session.execute(kind === "cells.edit" ? {kind, sheetId, ...point, input: "abcdef"}
    : {kind, sheetId, writes: [{...point, input: "abcdef"}]});
  expect(result.status).toBe("unchanged"); expect(session.snapshot().workbook.document()).toEqual(before);
  expect(cell(session)).toEqual({input: "abcdef", value: "abcdef", source: {kind: "text"}, richText: first});
  expect(session.snapshot().workbook.document().sheets[sheetId].cells).toHaveLength(1);
});
it.each([{runs: first, format: {bold: true}}, {runs: last, format: undefined}])("Replace promotes the first character in both directions: $runs", async ({runs, format}) => {
  const session = await fixture("abcdef", runs), before = session.snapshot().workbook.document();
  expect(await session.replaceAll({query: "e", replacement: "XY"})).toEqual({ok: true, replacementCount: 1});
  expect(cell(session)).toEqual({input: "abcdXYf", value: "abcdXYf", source: {kind: "text"}, ...(format ? {format} : {})});
  expect(session.snapshot().workbook.document().sheets[sheetId].cells).toHaveLength(1);
  const after = session.snapshot().workbook.document();
  expect((await session.undo())?.status).toBe("committed"); expect(session.snapshot().workbook.document()).toEqual(before);
  expect((await session.redo())?.status).toBe("committed"); expect(session.snapshot().workbook.document()).toEqual(after);
});
it("Trim promotes first-run font and publishes plain text", async () => {
  const session = await fixture(" abcdef ", [{text: " abc", font: {bold: true}}, {text: "def "}]);
  expect((await session.execute(getWorkbookTrimWhitespaceReadModel(session.snapshot()).command!)).status).toBe("committed");
  expect(cell(session)).toEqual({input: "abcdef", value: "abcdef", source: {kind: "text"}, format: {bold: true}});
  expect(session.snapshot().workbook.document().sheets[sheetId].cells).toHaveLength(1);
});
it("Text to Columns promotes the changed rich destination without contaminating its other output", async () => {
  const session = await fixture("abc,def", [{text: "abc", font: {bold: true}}, {text: ",def"}]);
  expect((await session.execute(getWorkbookTextToColumnsReadModel(session.snapshot()).command!)).status).toBe("committed");
  expect(cell(session)).toEqual({input: "abc", value: "abc", source: {kind: "text"}, format: {bold: true}});
  expect(cell(session, 0, 1)).toEqual({input: "def", value: "def", source: {kind: "text"}});
  expect(session.snapshot().workbook.document().sheets[sheetId].cells).toHaveLength(2);
});
it("a validation list pick promotes first-run font", async () => {
  const session = await fixture();
  expect((await session.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [{start: point, end: point}], allowBlank: true, invalidBehavior: "reject",
    condition: {kind: "list", source: {kind: "literal", values: ["abcdef", "new"]}}}})).status).toBe("committed");
  const model = getWorkbookValidationControlReadModel(session.snapshot()); expect(model?.options).toHaveLength(2);
  expect((await session.execute(model!.options[1].command)).status).toBe("committed");
  expect(cell(session)).toEqual({input: "new", value: "new", source: {kind: "text"}, format: {bold: true}});
  expect(session.snapshot().workbook.document().sheets[sheetId].cells).toHaveLength(1);
});
it("a hyperlink display-text change promotes the first run", async () => {
  const session = await fixture();
  expect((await session.execute({kind: "session.editHyperlink", sheetId, ...point, expectedRevision: session.snapshot().workbook.revision,
    draft: {displayText: "new", sheetId, targetKind: "url", targetText: "https://example.test", tooltip: ""}})).status).toBe("committed");
  expect(cell(session)).toEqual({input: "new", value: "new", source: {kind: "text"}, format: {bold: true},
    hyperlink: {kind: "external", target: "https://example.test/", display: "new"}});
  expect(session.snapshot().workbook.document().sheets[sheetId].cells).toHaveLength(1);
});
it("Format Painter via Paste Special Formats freezes the destination and promotes the rich source", async () => {
  const session = await fixture("uvwxyz", [{text: "uvw"}, {text: "xyz", font: {italic: true}}]);
  expect((await session.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 0, input: "source"}]})).status).toBe("committed");
  expect((await session.execute({kind: "cells.format", sheetId, writes: [{row: 1, col: 0, format: {bold: true, fontSize: 16, bgColor: "#ffff00"}}]})).status).toBe("committed");
  expect((await session.execute({kind: "range.pasteSpecial", sources: [session.snapshot().workbook.captureRange(sheetId, {start: {row: 1, col: 0}, end: {row: 1, col: 0}})], targetSheetId: sheetId,
    targetRange: {start: point, end: point}, options: {mode: "formats", operation: "none", transpose: false, skipBlanks: false}})).status).toBe("committed");
  expect(cell(session)).toEqual({input: "uvwxyz", value: "uvwxyz", source: {kind: "text"}, format: {bold: true, fontSize: 16, bgColor: "#ffff00"},
    richText: [{text: "uvw"}, {text: "xyz", font: {italic: true, bold: false, fontSize: 13}}]});
  expect(session.snapshot().workbook.document().sheets[sheetId].cells).toHaveLength(2);
});
it("table auto-expansion replays a promoted write idempotently", async () => {
  const session = await fixture();
  expect((await session.execute({kind: "range.move", sourceSheetId: sheetId, sourceRange: {start: point, end: point}, targetSheetId: sheetId, targetStart: {row: 2, col: 0}})).status).toBe("committed");
  expect((await session.execute({kind: "table.create", sheetId, name: "Rich", start: point, end: {row: 1, col: 0}})).status).toBe("committed");
  expect((await session.execute({kind: "table.setColumnFormula", tableId: "table-1", columnId: session.snapshot().workbook.document().tables["table-1"].columns[0].id, formula: "=42", overridePolicy: "replace"})).status).toBe("committed");
  expect(cell(session, 1)?.value).toEqual({kind: "number", value: 42});
  expect((await session.execute({kind: "cells.edit", sheetId, row: 2, col: 0, input: "new"})).status).toBe("committed");
  expect(cell(session, 2)).toEqual({input: "new", value: "new", source: {kind: "text"}, format: {bold: true}});
  expect(Object.values(session.snapshot().workbook.document().tables)).toHaveLength(1);
  expect(session.snapshot().workbook.document().tables["table-1"].range).toEqual({start: point, end: {row: 2, col: 0}});
  expect(session.snapshot().workbook.document().sheets[sheetId].cells).toHaveLength(3);
});

it("Replace keeps a rich total override in step through reload and totals hide/show", async () => {
  const seed = createWorkbookSession({rows: 20, cols: 10}, () => {});
  await seed.execute({kind: "table.create", sheetId, name: "Sales", start: point, end: {row: 2, col: 0}});
  await seed.execute({kind: "table.setTotalsVisible", tableId: "table-1", visible: true});
  const document = JSON.parse(JSON.stringify(seed.snapshot().workbook.document())); seed.dispose();
  const content = {kind: "literal", input: "Total", value: "Total", source: {kind: "text"}, runs: [{text: "To", font: {italic: true}}, {text: "tal"}]};
  document.sheets[sheetId].cells.find((entry: {row: number}) => entry.row === 3).data.content = content;
  document.tables["table-1"].columns[0].totalOverride = content;
  const loaded = loadWorkbookSession(document, {resultAgreement: "strict"}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  const session = loaded.session; sessions.push(session);
  expect(await session.replaceAll({query: "tal", replacement: "day"})).toEqual({ok: true, replacementCount: 1});
  const assertTotal = (current: WorkbookSession) => {
    expect(cell(current, 3)).toEqual({input: "Today", value: "Today", source: {kind: "text"}, format: {italic: true}});
    expect(current.snapshot().workbook.document().tables["table-1"].columns).toHaveLength(1);
    expect(current.snapshot().workbook.document().tables["table-1"].columns[0].totalOverride).toEqual({kind: "literal", input: "Today", value: "Today", source: {kind: "text"}});
    expect(current.snapshot().workbook.document().sheets[sheetId].cells).toHaveLength(2);
  };
  assertTotal(session);
  const strict = loadWorkbookSession(session.snapshot().workbook.document(), {resultAgreement: "strict"}, () => {});
  expect(strict.status).toBe("loaded"); if (strict.status !== "loaded") throw Error(strict.message);
  sessions.push(strict.session); assertTotal(strict.session);
  expect((await session.execute({kind: "table.setTotalsVisible", tableId: "table-1", visible: false})).status).toBe("committed");
  expect((await session.execute({kind: "table.setTotalsVisible", tableId: "table-1", visible: true})).status).toBe("committed");
  assertTotal(session);
});
