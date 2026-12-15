import {afterEach, expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookFormulaBarReadModel} from "../workbook-formula-bar";
import {getWorkbookTextToColumnsReadModel} from "../workbook-text-to-columns";

const sheetId = "sheet-1", sessions: ReturnType<typeof createWorkbookSession>[] = [];
afterEach(() => {for (const session of sessions.splice(0)) session.dispose();});
async function fixture(refreshPolicy: "onSourceChange" | "manual" = "onSourceChange") {
  const session = createWorkbookSession({rows: 30, cols: 12}, error => {throw error;}); sessions.push(session);
  expect((await session.execute({kind: "cells.write", sheetId, writes: [
    {row: 0, col: 0, input: "Date"}, {row: 0, col: 1, input: "Amount"},
    {row: 1, col: 0, input: "45293"}, {row: 1, col: 1, input: "0.123"},
    {row: 2, col: 0, input: "45300"}, {row: 2, col: 1, input: "0.456"},
  ]})).status).toBe("committed");
  expect((await session.execute({kind: "cells.format", sheetId,
    writes: [1, 2].map(row => ({row, col: 0, format: {displayFormat: "m/d/yyyy"}}))})).status).toBe("committed");
  expect((await session.execute({kind: "pivot.create", name: "Report", sheetId, anchor: {row: 0, col: 4},
    source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}},
      fieldIds: ["date", "amount"], refreshPolicy},
    definition: {rowFieldIds: ["date"], columnFieldIds: [], filters: [],
      measures: [{id: "amount", sourceFieldId: "amount", caption: "Amount", summarizeBy: "sum", displayFormat: "0.00%"}]}})).status).toBe("committed");
  expect(session.snapshot().workbook.pivotReports()).toHaveLength(1);
  return session;
}

it("pivot date selection supplies regional formula bar input and F2 draft", async () => {
  const session = await fixture(); session.selectCell(sheetId, {row: 1, col: 4});
  const before = session.snapshot();
  expect(getWorkbookFormulaBarReadModel(before).input).toBe("1/2/2024");
  session.beginEdit();
  expect(session.snapshot().editing).toMatchObject({cell: {row: 1, col: 4}, input: "1/2/2024"});
  expect(session.snapshot().workbook).toBe(before.workbook);
  expect(session.snapshot().history).toBe(before.history);
});

it("Replace All dates skips every pivot cell, replaces two ordinary dates and is one undo step", async () => {
  // Manual refresh separates replacement from the later source-driven label changes.
  const session = await fixture("manual");
  await session.clearHistory();
  const before = session.snapshot(), range = {start: {row: 0, col: 4}, end: {row: 3, col: 5}};
  const pivotCells = before.workbook.cells(sheetId, range);
  expect(pivotCells).toHaveLength(8);
  expect(await session.replaceAll({query: "2024", replacement: "2025"})).toEqual({ok: true, replacementCount: 2});
  const after = session.snapshot();
  expect(after.workbook.cells(sheetId, {start: {row: 0, col: 0}, end: {row: 3, col: 5}})).toHaveLength(14);
  expect(after.workbook.cell(sheetId, {row: 1, col: 0})?.value).toEqual({kind: "number", value: 45659});
  expect(after.workbook.cell(sheetId, {row: 2, col: 0})?.value).toEqual({kind: "number", value: 45666});
  expect(after.workbook.cells(sheetId, range)).toEqual(pivotCells);
  expect(after.history).toMatchObject({undoDepth: 1, redoDepth: 0});
  expect(after.workbook.findCells({sheetId, query: "1/2/2024", lookIn: "formulas", matchEntireCell: true})
    .map(match => match.address)).toEqual(["E2"]);
  expect((await session.undo())?.status).toBe("committed");
  expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  expect(session.snapshot().workbook.cells(sheetId, range)).toEqual(pivotCells);
  expect(session.snapshot().history).toMatchObject({undoDepth: 0, redoDepth: 1});
  expect((await session.redo())?.status).toBe("committed");
  expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
  expect((await session.execute({kind: "pivot.refresh", pivotIds: [after.workbook.pivotReports()[0].id]})).status).toBe("committed");
  const refreshed = session.snapshot().workbook;
  expect(refreshed.cells(sheetId, range)).toHaveLength(8);
  expect(refreshed.cell(sheetId, {row: 1, col: 4})?.value).toEqual({kind: "number", value: 45659});
  expect(refreshed.cell(sheetId, {row: 2, col: 4})?.value).toEqual({kind: "number", value: 45666});
  expect(refreshed.cellEditorInput(sheetId, {row: 1, col: 4})).toBe("1/2/2025");
  expect(refreshed.cellEditorInput(sheetId, {row: 2, col: 4})).toBe("1/9/2025");
});

it("Text to Columns previews the pivot date using regional editor text", async () => {
  const session = await fixture(); session.selectCell(sheetId, {row: 1, col: 4});
  expect(getWorkbookTextToColumnsReadModel(session.snapshot(), {delimiter: "/"}).preview)
    .toMatchObject({rowCount: 1, columnCount: 3, rows: [["1", "2", "2024"]]});
});
