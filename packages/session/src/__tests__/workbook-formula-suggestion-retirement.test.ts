import {afterEach, expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Formula suggestions must not load the legacy engine");});
vi.mock("../SpreadsheetSession", () => {throw Error("Formula suggestions must use the current session");});
import {FORMULA_FUNCTION_PACK as aggregates} from "@msheet/formula-pack-aggregates";
import {createWorkbookSession, loadWorkbookSession, getWorkbookFormulaSuggestionsReadModel as model, type WorkbookSession} from "../runtime";
const sheetId = "sheet-1", sessions: WorkbookSession[] = [];
function setup() {const s = createWorkbookSession({rows: 20, cols: 10, formulaFunctionPacks: [aggregates]}, error => {throw error;}); sessions.push(s); return s;}
afterEach(() => {for (const s of sessions.splice(0)) s.dispose();});
it("infers the adjacent column without crossing nonnumeric cells", async () => {
  const s = setup(); await s.pasteText("Heading\n10\n20"); s.selectCell(sheetId, {row: 3, col: 0});
  const before = s.snapshot();
  expect(model(before).primary).toEqual({direction: "column", enabled: true, formula: "=SUM(A2:A3)", function: "sum",
    sourceRange: {start: {row: 1, col: 0}, end: {row: 2, col: 0}}, target: {row: 3, col: 0}});
  expect(s.snapshot()).toBe(before);
});
it("chooses the longer row run, prefers columns on ties and excludes the target", async () => {
  const s = setup();
  expect((await s.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 3, input: "100"}, {row: 2, col: 1, input: "3"}, {row: 2, col: 2, input: "4"}]})).status).toBe("committed");
  s.selectCell(sheetId, {row: 2, col: 3});
  expect(model(s.snapshot()).options.find(option => option.function === "average")).toMatchObject({direction: "row", formula: "=AVERAGE(B3:C3)", sourceRange: {start: {row: 2, col: 1}, end: {row: 2, col: 2}}, target: {row: 2, col: 3}});
  expect((await s.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 2, input: "50"}]})).status).toBe("committed"); s.selectCell(sheetId, {row: 2, col: 2});
  expect(model(s.snapshot()).options.find(option => option.function === "max")).toMatchObject({direction: "column", formula: "=MAX(C2)"});
});
it("offers all five editable empty-argument formulas when no safe range exists", () => {
  const s = setup(), before = s.snapshot();
  expect(model(before).options.map(option => option.formula)).toEqual(["=SUM()", "=AVERAGE()", "=COUNT()", "=MIN()", "=MAX()"]);
  expect(s.snapshot()).toBe(before);
});
it("localizes an average preview while storing canonical input and calculated value", async () => {
  const s = setup(); await s.execute({kind: "workbook.setSettings", settings: {locale: "fr-FR", functionLanguage: "fr"}});
  await s.pasteText("10\n20"); s.selectCell(sheetId, {row: 2, col: 0});
  const before = s.snapshot();
  expect(model(before).options.find(option => option.function === "average")?.formula).toBe("=MOYENNE(A1:A2)");
  expect(s.startFormulaSuggestion("average")).toBe(true); expect(s.snapshot().editing?.input).toBe("=MOYENNE(A1:A2)");
  expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
  expect((await s.commitEdit())?.status).toBe("committed");
  expect(s.snapshot().workbook.cell(sheetId, {row: 2, col: 0})).toMatchObject({input: "=AVERAGE(A1:A2)", value: {kind: "number", value: 15}});
});
it("keeps previews out of the document, commits once and restores exact history and serialized content", async () => {
  const s = setup(); await s.pasteText("10\n20"); s.selectCell(sheetId, {row: 2, col: 0}); s.copySelection();
  const before = s.snapshot(); expect(s.startFormulaSuggestion("sum")).toBe(true);
  expect(s.snapshot().editing).toMatchObject({cell: {row: 2, col: 0}, input: "=SUM(A1:A2)"});
  expect(s.snapshot().selection).toBe(before.selection); expect(s.snapshot().clipboardOverlayVisible).toBe(false);
  expect(s.snapshot().workbook).toBe(before.workbook); expect(s.snapshot().history).toEqual(before.history);
  const preview = s.snapshot(); expect(s.startFormulaSuggestion("sum")).toBe(false); expect(s.snapshot()).toBe(preview);
  s.setEditInput("=AVERAGE(A1:A2)"); expect((await s.commitEdit())?.status).toBe("committed");
  expect(s.snapshot().workbook.cell(sheetId, {row: 2, col: 0})).toMatchObject({input: "=AVERAGE(A1:A2)", value: {kind: "number", value: 15}});
  const after = s.snapshot().workbook.document(); expect(s.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
  await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
  await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after);
  const loaded = loadWorkbookSession(JSON.parse(JSON.stringify(after)), {formulaFunctionPacks: [aggregates]}, error => {throw error;}); expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error("Expected reload"); sessions.push(loaded.session);
  expect(loaded.session.snapshot().workbook.document()).toEqual(after);
  expect(loaded.session.snapshot().workbook.cell(sheetId, {row: 2, col: 0})).toMatchObject({input: "=AVERAGE(A1:A2)", value: {kind: "number", value: 15}});
});
it("cancels a count preview without changing selection, document or history", async () => {
  const s = setup(); await s.pasteText("8"); s.selectCell(sheetId, {row: 1, col: 0}); const before = s.snapshot();
  expect(s.startFormulaSuggestion("count")).toBe(true); s.cancelEdit();
  expect(s.snapshot().selection).toBe(before.selection); expect(s.snapshot().history).toEqual(before.history);
  expect(s.snapshot().workbook).toBe(before.workbook); expect(s.snapshot().workbook.cell(sheetId, {row: 1, col: 0})).toBeUndefined();
});
it("preserves a newer copy after a subscriber cancels the formula preview", async () => {
  const s = setup(); await s.pasteText("8"); s.selectCell(sheetId, {row: 1, col: 0}); s.copySelection();
  let copied = false; let newer: ReturnType<WorkbookSession["snapshot"]>["clipboard"] = null;
  s.subscribe(() => {if (!copied && s.snapshot().editing) {copied = true; s.cancelEdit(); expect(s.copySelection().status).toBe("copied"); newer = s.snapshot().clipboard;}});
  expect(s.startFormulaSuggestion("sum")).toBe(true); expect(copied).toBe(true);
  expect(newer).not.toBeNull(); expect(s.snapshot().clipboard).toBe(newer); expect(s.snapshot().clipboardOverlayVisible).toBe(true);
});
