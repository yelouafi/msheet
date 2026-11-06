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
