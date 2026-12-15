import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {getWorkbookTableFilterColorsReadModel} from "../workbook-table-filter-colors";
import {expect, it} from "vitest";
import {createWorkbookSession, loadWorkbookSession} from "../workbook-session";
import {OFFICE_COLOR_THEME} from "@msheet/core/colors";
import {getWorkbookToolbarBordersReadModel} from "../workbook-toolbar-borders";
const id = "sheet-1", at = {row: 0, col: 0};
it("portable clipboard preserves source default links against the destination palette and rejects linked CF atomically", async () => {
  const base = createWorkbookSession({rows: 8, cols: 8}, () => {}), document = base.snapshot().workbook.document();
  const source = loadWorkbookSession({...document, defaultTextColor: {kind: "theme", slot: "lt2", tint: -0.5}}, {}, () => {});
  const target = loadWorkbookSession({...document, colorTheme: {colors: {...OFFICE_COLOR_THEME.colors, lt2: "#404040"}}}, {}, () => {});
  expect(source.status).toBe("loaded"); expect(target.status).toBe("loaded");
  if (source.status !== "loaded" || target.status !== "loaded") throw Error("Expected loaded sessions");
  expect(source.session.copySelection().status).toBe("copied");
  const captures = source.session.exportClipboardDocuments()!;
  expect(captures).toHaveLength(1);
  expect(captures[0].sheet.cells).toHaveLength(0);
  expect((await target.session.pasteClipboardDocuments(captures)).status).toBe("committed");
  expect(target.session.snapshot().workbook.document().sheets[id].cells).toHaveLength(1);
  expect(target.session.snapshot().workbook.cell(id, at)?.format).toEqual({textColor: {kind: "theme", slot: "lt2", tint: -0.5}});
  expect(target.session.snapshot().workbook.format(id, at).format?.textColor).toEqual({hex: "#202020"});
  const before = target.session.snapshot();
  const invalid = [{...captures[0], sheet: {...captures[0].sheet, conditionalFormats: [{id: "bad", priority: 0, ranges: [{start: at, end: at}], condition: {type: "formula", formula: "=TRUE"}, format: {bgColor: {kind: "theme", slot: "accent1"}}}]}}];
  expect(await target.session.pasteClipboardDocuments(invalid)).toMatchObject({status: "rejected", code: "invalidClipboardDocument", message: "Conditional-format rule colors must be concrete RGB."});
  expect(target.session.snapshot()).toBe(before);
  source.session.dispose(); target.session.dispose(); base.dispose();
});
it("canonical border preferences compare color values and display resolved RGB without creating history", () => {
  const session = createWorkbookSession({}, () => {}), history = session.snapshot().history;
  session.setBorderStyle({color: {kind: "theme", slot: "accent1", tint: -0}, width: 3, lineStyle: "double"});
  const before = session.snapshot();
  session.setBorderStyle({color: {kind: "theme", slot: "accent1", tint: 0}});
  expect(session.snapshot()).toBe(before);
  expect(session.snapshot().borderStyle.color).toEqual({kind: "theme", slot: "accent1"});
  expect(getWorkbookToolbarBordersReadModel(before).color).toBe("#4472c4");
  expect(session.snapshot().history).toBe(history);
  session.dispose();
});

it.each([true, false])("filter menu and commands share Automatic source classification, stored default=%s", async stored => {
  const base = createWorkbookSession({rows: 8, cols: 2}, () => {});
  const loaded = loadWorkbookSession({...base.snapshot().workbook.document(), defaultTextColor: stored ? {kind: "theme", slot: "dk1"} : undefined,
    colorTheme: {colors: {...OFFICE_COLOR_THEME.colors, dk1: "#404040"}}}, {}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  const session = loaded.session;
  await session.execute({kind: "cells.write", sheetId: id, writes: [{...at, input: "Header"}, {row: 1, col: 0, input: "Inherited"}, {row: 2, col: 0, input: "Explicit"}, {row: 3, col: 0, input: "RGB"}]});
  await session.execute({kind: "cells.format", sheetId: id, writes: [{row: 2, col: 0, format: {textColor: stored ? {kind: "theme", slot: "dk1"} : "#000000"}}, {row: 3, col: 0, format: {textColor: stored ? "#404040" : "#000000"}}]});
  await session.execute({kind: "table.create", sheetId: id, start: at, end: {row: 3, col: 0}});
  const table = session.snapshot().workbook.tables["table-1"];
  const model = getWorkbookTableFilterColorsReadModel(session.snapshot(), table.id, table.columns[0].id);
  expect(model.status).toBe("available"); if (model.status !== "available") throw Error(model.status);
  const options = model.options.filter(option => option.target === "textColor");
  expect(options).toHaveLength(2);
  expect(options.map(option => [option.color, option.count])).toEqual(stored ? [[null, 2], ["#404040", 1]] : [[null, 1], ["#000000", 2]]);
  expect((await session.execute(options[0].filterCommand)).status).toBe("committed");
  expect(session.snapshot().workbook.sheet(id).filteredRows).toEqual(stored ? {3: true} : {2: true, 3: true});
  expect((await session.execute(options[1].filterCommand)).status).toBe("committed");
  expect(session.snapshot().workbook.sheet(id).filteredRows).toEqual(stored ? {1: true, 2: true} : {1: true});
  session.dispose(); base.dispose();
});

it("portable hyperlink capture metadata rejects invalid positions before any session publication", async () => {
  const session = createWorkbookSession({formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  await session.execute({kind: "cells.write", sheetId: id, writes: [{...at, input: '=HYPERLINK("https://example.com","Link")'}]});
  expect(session.copySelection().status).toBe("copied");
  const captures = session.exportClipboardDocuments()!;
  expect(captures).toHaveLength(1);
  expect(captures[0].sheet.cells).toHaveLength(1);
  expect(captures[0].sheet.cells[0].data.format).toBeUndefined();
  expect(captures[0].colorContext?.formulaHyperlinkCells).toEqual([{row: 0, col: 0}]);
  const before = session.snapshot();
  const result = await session.pasteClipboardDocuments([{...captures[0], colorContext: {...captures[0].colorContext, formulaHyperlinkCells: [{row: 0, col: 0}, {row: 0, col: 0}]}}]);
  expect(result).toMatchObject({status: "rejected", code: "invalidClipboardDocument", message: "Invalid formula hyperlink capture position."});
  expect(session.snapshot()).toBe(before);
  expect(session.snapshot().history).toBe(before.history);
  session.dispose();
});
