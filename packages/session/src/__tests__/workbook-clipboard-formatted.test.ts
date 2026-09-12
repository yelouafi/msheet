import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";

it("copies displayed numeric text while rich paste retains literal numeric values and formatting", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {}), sheetId = "sheet-1";
  await session.pasteText("20\t=10+20");
  await session.execute({kind: "cells.format", sheetId, writes: [0, 1].map(col => ({row: 0, col, format: {displayFormat: "0.00"}}))});
  await session.execute({kind: "workbook.setSettings", settings: {locale: "fr-FR", decimalSeparator: ",", thousandsSeparator: " "}});
  const copied = session.copySelection(); expect(copied).toMatchObject({status: "copied", text: "20,00\t30,00"});
  await session.selectCell(sheetId, {row: 2, col: 0});
  expect((await session.pasteClipboard()).status).toBe("committed");
  expect(session.snapshot().workbook.cell(sheetId, {row: 2, col: 0})).toMatchObject({input: "20", value: {kind: "number", value: 20}, format: {displayFormat: "0.00"}});
  expect(session.snapshot().workbook.cell(sheetId, {row: 2, col: 1})).toMatchObject({input: "=10+20"});
  expect(copied).toMatchObject({text: "20,00\t30,00"});
  session.dispose();
});

it("copies retained PivotTable value formats to text and detached editable cells", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {}), sheetId = "sheet-1";
  await session.pasteText("Region\tSales\nEast\t20\nWest\t30");
  await session.execute({kind: "pivot.create", name: "Report", sheetId, anchor: {row: 5, col: 0},
    source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: ["region", "sales"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["region"], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum", displayFormat: "0.00"}]}});
  session.select(sheetId, {activeCell: {row: 6, col: 1}, ranges: [{start: {row: 6, col: 1}, end: {row: 8, col: 1}}]});
  expect(session.copySelection()).toMatchObject({status: "copied", text: "20.00\n30.00\n50.00"});
  await session.selectCell(sheetId, {row: 0, col: 5});
  expect((await session.pasteClipboard()).status).toBe("committed");
  expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 5})).toMatchObject({input: "20", value: {kind: "number", value: 20}, format: {displayFormat: "0.00"}});
  expect((await session.pasteText("99")).status).toBe("committed");
  expect(session.snapshot().workbook.cell(sheetId, {row: 6, col: 1})?.value).toEqual({kind: "number", value: 20});
  session.dispose();
});
