import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use the current workbook runtime");});
vi.mock("@msheet/session", () => {throw Error("Use the current session runtime");});
import {createWorkbookSession, getWorkbookTableFilterHeadersReadModel} from "@msheet/session/runtime";
import {loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
it("round-trips the original table sort/filter with formulas, notes, links, formatting and validation", async () => {
  const s = createWorkbookSession({rows: 24, cols: 14}, error => {throw error;}), sheetId = "sheet-1";
  try {
    expect(await s.pasteText("Name\tQty\tAmount\nBravo\t2\t=B2*10\nAlpha\t1\t=B3*10\nCharlie\t3\t=B4*10")).toMatchObject({status: "committed"});
    expect(await s.execute({kind: "cells.format", sheetId, writes: [{row: 2, col: 2, format: {bgColor: "#ede9fe", textColor: "#5b21b6"}}]})).toMatchObject({status: "committed"});
    expect(await s.execute({kind: "cells.annotate", sheetId, writes: [{row: 2, col: 0, hyperlink: {kind: "external", target: "https://example.com/alpha"}, note: {author: "Lin", text: "Alpha row"}}]})).toMatchObject({status: "committed"});
    const validation = {ranges: [{start: {row: 1, col: 0}, end: {row: 3, col: 0}}], condition: {kind: "list" as const, source: {kind: "literal" as const, values: ["Alpha", "Bravo", "Charlie"]}}, allowBlank: true, invalidBehavior: "reject" as const};
    expect(await s.execute({kind: "dataValidation.create", sheetId, definition: validation})).toMatchObject({status: "committed"});
    expect(await s.execute({kind: "table.create", sheetId, name: "MutationTable", start: {row: 0, col: 0}, end: {row: 3, col: 2}})).toMatchObject({status: "committed"});
    const before = s.snapshot();
    expect(await s.execute({...getWorkbookTableFilterHeadersReadModel(before)[0].clearCommand, criterion: {type: "notEquals", value: "Charlie"}})).toMatchObject({status: "committed"});
    const filtered = s.snapshot();
    expect(await s.execute(getWorkbookTableFilterHeadersReadModel(filtered)[0].sortOptions[0].command)).toMatchObject({status: "committed"});
    const sorted = s.snapshot(), source = sorted.workbook;
    expect(source.cell(sheetId, {row: 1, col: 0})?.input).toBe("Alpha");
    expect(source.cell(sheetId, {row: 1, col: 2})?.input).toBe("=B2*10");
    expect(source.cell(sheetId, {row: 1, col: 0})?.note).toEqual({author: "Lin", text: "Alpha row"});
    expect(source.tables["table-1"].filter).toEqual({criteria: {0: {type: "notEquals", value: "Charlie"}}, sort: {kind: "value", col: 0, order: "asc"}});
    expect(source.sheet(sheetId).filteredRows).toEqual({3: true});
    expect(sorted.history.undoDepth).toBe(before.history.undoDepth + 2);
    for (const expected of [filtered, before]) {await s.undo(); expect(s.snapshot().workbook.document()).toEqual(expected.workbook.document());}
    for (const expected of [filtered, sorted]) {await s.redo(); expect(s.snapshot().workbook.document()).toEqual(expected.workbook.document());}
    const adapter = new RuntimeMsheetFormatAdapter({}), document = s.snapshot().workbook.document();
    const exported = await adapter.export(document), imported = await adapter.import(exported.bytes);
    expect(exported.diagnostics).toEqual([]); expect(imported.diagnostics).toEqual([]);
    expect(imported.document).toEqual(document);
    const loaded = loadWorkbookRuntime(imported.document, {}, error => {throw error;});
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      const result = loaded.runtime.snapshot(), id = result.sheets[0].id;
      // Compare the full original fixture grid, including formerly occupied cells.
      for (let row = 0; row < 24; row++) for (let col = 0; col < 14; col++) {
        const project = (cell: ReturnType<typeof source.cell>) => cell && ({input: cell.input, value: cell.value, format: cell.format, hyperlink: cell.hyperlink, note: cell.note, commentThread: cell.commentThread});
        expect(project(result.cell(id, {row, col}))).toEqual(project(source.cell(sheetId, {row, col})));
      }
      expect(result.sheet(id).filteredRows).toEqual({3: true});
      expect(result.sheet(id).filters).toEqual(source.sheet(sheetId).filters);
      expect(result.sheet(id).merges).toEqual(source.sheet(sheetId).merges);
      expect(result.sheet(id).borderEdges).toEqual(source.sheet(sheetId).borderEdges);
      expect(Object.values(result.tables)).toHaveLength(1);
      const table = Object.values(result.tables)[0], original = source.tables["table-1"];
      expect({name: table.name, range: table.range, columns: table.columns.map(c => c.name), hasHeaders: table.hasHeaders, showTotals: table.showTotals, style: table.style, filter: table.filter}).toEqual({name: original.name, range: original.range, columns: original.columns.map(c => c.name), hasHeaders: original.hasHeaders, showTotals: original.showTotals, style: original.style, filter: original.filter});
      for (let row = 1; row <= 3; row++) {
        expect(result.dataValidation(id, {row, col: 0})?.rule).toMatchObject(validation);
        expect(result.cell(id, {row, col: 2})?.value).toEqual({kind: "number", value: row * 10});
      }
    } finally {loaded.runtime.dispose();}
  } finally {s.dispose();}
});
