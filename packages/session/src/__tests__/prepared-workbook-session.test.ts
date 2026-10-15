import {expect, it} from "vitest";
import {createWorkbookRuntime, prepareWorkbookLoad, packAuthoredCellPages} from "@msheet/workbook-runtime";
import {loadPreparedWorkbookSession} from "../index";

it.each(["document", "replay", "pages"])("starts fresh session history and supports edits and exact undo after %s adoption", async mode => {
  const source = createWorkbookRuntime({rows: 10, cols: 5}, error => {throw error;});
  await source.execute({kind: "cells.write", sheetId: "sheet-1", writes: Array.from({length: 8}, (_, row) => [{row, col: 0, input: "3"}, {row, col: 1, input: "=A1+1"}]).flat()});
  const document = source.snapshot().document(); source.dispose();
  const {results, ...authored} = document;
  const {cells: _cells, pivots: _pivots, ...metadata} = results;
  const replayAuthored = mode === "pages" ? {...authored, sheets: Object.fromEntries(Object.entries(authored.sheets)
    .map(([id, sheet]) => [id, {...sheet, cells: packAuthoredCellPages(sheet.cells)}]))} : authored;
  const input = mode === "document" ? document : {kind: "authored-recalculation", authored: replayAuthored,
    replay: {...metadata, spillClaims: {"sheet-1": []}, pivots: {}}};
  const load = prepareWorkbookLoad(input, {});
  if (load.status !== "prepared") throw Error(load.message);
  const loaded = loadPreparedWorkbookSession(load.prepared, {}, error => {throw error;});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  const {session} = loaded;
  try {
    expect(session.snapshot().history).toMatchObject({undoDepth: 0, redoDepth: 0});
    expect(session.snapshot().workbook.document()).toEqual(document);
    expect((await session.pasteText("10")).status).toBe("committed");
    expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 1})?.value).toEqual({kind: "number", value: 11});
    expect(session.snapshot().history.undoDepth).toBe(1);
    expect(await session.undo()).toMatchObject({status: "committed"});
    expect(session.snapshot().workbook.document()).toEqual(document);
    expect(await session.redo()).toMatchObject({status: "committed"});
    expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 1})?.value).toEqual({kind: "number", value: 11});
    expect(() => loadPreparedWorkbookSession(load.prepared, {}, () => {})).toThrow("unused prepared workbook load");
  } finally {session.dispose();}
});
