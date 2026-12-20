import {expect, it} from "vitest";
import {createWorkbookSession, loadWorkbookSession} from "../workbook-session";
import {getWorkbookCellReadModel, getWorkbookCellTextReadModel} from "../workbook-cell-read-model";
import {getWorkbookPrintReadModel} from "../workbook-print-read-model";
import {formatDisplayFormatPreview} from "../display-format-menu";

const sheetId = "sheet-1";
const accounting = String.raw`_-* #,##0.00\ _F_-;\-* #,##0.00\ _F_-;_-* "-"??\ _F_-;_-@_-`;
it("publishes fill in cell, text and print reads while clipboard keeps accounting text", async () => {
  const session = createWorkbookSession({rows: 3, cols: 3, settings: {locale: "en-US"}}, error => {throw error;});
  try {
    expect((await session.execute({kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "-1234.5"}, {row: 0, col: 1, input: "7"}, {row: 0, col: 2, input: "abc"}]},
      {kind: "cells.format", sheetId, writes: [accounting, "*-0", "@*."].map((displayFormat, col) => ({row: 0, col, format: {displayFormat}}))},
    ]})).status).toBe("committed");
    session.select(sheetId, {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 2}}]});
    expect(session.copySelection()).toMatchObject({status: "copied", text: "-1,234.50   \t7\tabc", clipboard: {rows: 1, cols: 3}});
    const snapshot = session.snapshot();
    expect(getWorkbookCellReadModel(snapshot, {row: 0, col: 0}).display).toEqual({text: "-1,234.50   ", fill: {char: " ", index: 1}});
    expect(getWorkbookCellTextReadModel(snapshot.workbook, sheetId, {row: 0, col: 0}).display).toEqual({text: "-1,234.50   ", fill: {char: " ", index: 1}});
    const print = getWorkbookPrintReadModel(snapshot);
    expect(print.sheets).toHaveLength(1);
    expect(print.sheets[0].cells.map(cell => ({text: cell.text, fill: cell.fill}))).toEqual([
      {text: "-1,234.50   ", fill: {char: " ", index: 1}}, {text: "7", fill: {char: "-", index: 0}}, {text: "abc", fill: {char: ".", index: 3}},
    ]);
  } finally {session.dispose();}
});

it("drops fill when sheet zero display blanks text", async () => {
  const seed = createWorkbookSession({rows: 2, cols: 2}, error => {throw error;});
  const document = seed.snapshot().workbook.document(); seed.dispose();
  const loaded = loadWorkbookSession({...document, sheets: {...document.sheets, [sheetId]: {...document.sheets[sheetId], showZeros: false}}}, {}, error => {throw error;});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  const session = loaded.session;
  try {
    expect((await session.execute({kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "0"}]},
      {kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {displayFormat: "*-0"}}]},
    ]})).status).toBe("committed");
    expect(getWorkbookCellReadModel(session.snapshot(), {row: 0, col: 0}).display).toEqual({text: ""});
    expect(getWorkbookCellTextReadModel(session.snapshot().workbook, sheetId, {row: 0, col: 0}).display).toEqual({text: ""});
  } finally {session.dispose();}
});

it("drops fill on format menu preview text rewrites", () => {
  expect(formatDisplayFormatPreview({input: "-1234.5", value: {kind: "number", value: -1234.5}}, accounting,
    "en-US", "mdy", ".", ",", "en")).toEqual({text: "-1,234.50   "});
});
