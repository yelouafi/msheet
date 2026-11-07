import {expect, it} from "vitest";
import {createWorkbookSession, loadWorkbookSession} from "../workbook-session";
import {getWorkbookCellReadModel} from "../workbook-cell-read-model";
import {getWorkbookCellShiftDialogReadModel} from "../workbook-cell-shift-dialog";

const sheetId = "sheet-1";
it("publishes the effective fill for empty cells and projects axis formats through entireRow spliceSelection", async () => {
  const seed = createWorkbookSession({rows: 20, cols: 26}, () => {}), document = seed.snapshot().workbook.document(); seed.dispose();
  const loaded = loadWorkbookSession({...document, sheets: {...document.sheets, [sheetId]: {...document.sheets[sheetId],
    columnFormats: [{start: 3, end: 16383, format: {bgColor: "#ffffff"}}], rowFormats: [{start: 5, end: 5, format: {bold: true}}],
  }}}, {}, error => {throw error;});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  const session = loaded.session;
  try {
    expect(getWorkbookCellReadModel(session.snapshot(), {row: 0, col: 3})).toMatchObject({hasContent: false, cell: {format: {bgColor: "#ffffff"}}});
    expect(getWorkbookCellReadModel(session.snapshot(), {row: 0, col: 2}).cell?.format?.bgColor).toBeUndefined();
    session.goTo("A7:C7"); await session.requestCellShiftAvailability();
    const before = session.snapshot(), options = getWorkbookCellShiftDialogReadModel(before, "insert").options;
    expect(options).toHaveLength(4);
    const entireRow = options.find(option => option.id === "entireRow")!;
    expect(entireRow).toMatchObject({enabled: true, command: {kind: "session.spliceSelection", axis: "row", operation: "insertBefore"}});
    expect((await session.execute(entireRow.command)).status).toBe("committed");
    const after = session.snapshot();
    expect(after.workbook.document().sheets[sheetId].rowFormats).toEqual([{start: 5, end: 6, format: {bold: true}}]);
    expect(after.workbook.document().sheets[sheetId].columnFormats).toEqual([{start: 3, end: 16383, format: {bgColor: "#ffffff"}}]);
    expect(getWorkbookCellReadModel(after, {row: 6, col: 3}).cell?.format).toEqual({bold: true});
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
  } finally {session.dispose();}
});

it("projects column formats through entireColumn spliceSelection with exact undo and redo", async () => {
  const seed = createWorkbookSession({rows: 20, cols: 26}, () => {}), document = seed.snapshot().workbook.document(); seed.dispose();
  const loaded = loadWorkbookSession({...document, sheets: {...document.sheets, [sheetId]: {...document.sheets[sheetId],
    columnFormats: [{start: 3, end: 5, format: {bgColor: "#ffffff"}}], rowFormats: [{start: 5, end: 5, format: {bold: true}}],
  }}}, {}, error => {throw error;});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  const session = loaded.session;
  try {
    session.goTo("G1:G3"); await session.requestCellShiftAvailability();
    const before = session.snapshot(), options = getWorkbookCellShiftDialogReadModel(before, "insert").options;
    expect(options).toHaveLength(4);
    const entireColumn = options.find(option => option.id === "entireColumn")!;
    expect(entireColumn).toMatchObject({enabled: true, command: {kind: "session.spliceSelection", axis: "column", operation: "insertBefore"}});
    expect((await session.execute(entireColumn.command)).status).toBe("committed");
    const after = session.snapshot(), sheet = after.workbook.document().sheets[sheetId];
    expect(sheet.columnFormats).toEqual([{start: 3, end: 6, format: {bgColor: "#ffffff"}}]);
    expect(sheet.rowFormats).toEqual([{start: 5, end: 5, format: {bold: true}}]);
    expect(sheet.gridCols).toBe(27);
    expect(getWorkbookCellReadModel(before, {row: 0, col: 6}).cell?.format?.bgColor).toBeUndefined();
    expect(getWorkbookCellReadModel(after, {row: 0, col: 6}).cell?.format).toEqual({bgColor: "#ffffff"});
    expect(getWorkbookCellReadModel(after, {row: 5, col: 6}).cell?.format).toEqual({bold: true});
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(getWorkbookCellReadModel(session.snapshot(), {row: 0, col: 6}).cell?.format?.bgColor).toBeUndefined();
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
    expect(getWorkbookCellReadModel(session.snapshot(), {row: 0, col: 6}).cell?.format).toEqual({bgColor: "#ffffff"});
  } finally {session.dispose();}
});

it("uses authored axis formats for toolbar state, relative commands, status summaries and lock reads", async () => {
  const {getWorkbookToolbarFormattingReadModel} = await import("../workbook-toolbar-formatting");
  const {getWorkbookStatusBarReadModel} = await import("../workbook-status-bar");
  const {getWorkbookCellLockReadModel} = await import("../workbook-protection");
  const seed = createWorkbookSession({rows: 20, cols: 26}, () => {}), document = seed.snapshot().workbook.document(); seed.dispose();
  const loaded = loadWorkbookSession({...document, sheets: {...document.sheets, [sheetId]: {...document.sheets[sheetId],
    columnFormats: [{start: 2, end: 2, format: {bgColor: "#00FF00", fontSize: 14, displayFormat: "0%"}},
      {start: 3, end: 3, format: {bold: true}}, {start: 7, end: 7, format: {displayFormat: "0%"}},
      {start: 8, end: 8, format: {displayFormat: "@"}}, {start: 12, end: 12, format: {locked: false}}],
    rowFormats: [{start: 9, end: 9, format: {bgColor: "#0000FF"}}],
  }}}, {}, () => {});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  const session = loaded.session;
  try {
    session.goTo("C5");
    const toolbar = getWorkbookToolbarFormattingReadModel(session.snapshot());
    expect(toolbar.activeCellFormat?.bgColor).toBe("#00ff00");
    expect(toolbar.currentFontSize).toBe(14); expect(toolbar.currentDisplayFormat).toBe("0%");
    expect(session.snapshot().workbook.cell(sheetId, {row: 4, col: 2})).toBeUndefined();
    expect((await session.execute({kind: "session.stepFontSize", delta: 1})).status).toBe("committed");
    expect(session.snapshot().workbook.cell(sheetId, {row: 4, col: 2})?.format).toEqual({bgColor: "#00ff00", fontSize: 15, displayFormat: "0%"});
    expect(session.snapshot().workbook.format(sheetId, {row: 4, col: 2}).format?.bgColor).toEqual({hex: "#00ff00"});
    expect((await session.execute({kind: "session.stepDecimalPlaces", delta: 1})).status).toBe("committed");
    expect(session.snapshot().workbook.cell(sheetId, {row: 4, col: 2})?.format?.displayFormat).toBe("0.0%");
    session.goTo("D5");
    await session.execute({kind: "session.toggleTextStyle", style: "bold"});
    expect(session.snapshot().workbook.format(sheetId, {row: 4, col: 3}).format?.bold).toBe(false);
    await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 7, input: "0.25"}, {row: 1, col: 7, input: "0.5"}]});
    expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 7})?.format).toBeUndefined();
    session.goTo("H1:H2");
    expect(getWorkbookStatusBarReadModel(session.snapshot()).selection).toEqual({average: 0.375, countNonBlank: 2,
      countNumbers: 2, maximum: 0.5, minimum: 0.25, sum: 0.75, displayFormat: "0%"});
    session.goTo("M1:M2"); expect(getWorkbookCellLockReadModel(session.snapshot())).toBe("unlocked");
    session.goTo("L1:M2"); expect(getWorkbookCellLockReadModel(session.snapshot())).toBe("mixed");
    expect(session.snapshot().workbook.document().sheets[sheetId].cells).toHaveLength(4);
  } finally {session.dispose();}
});
