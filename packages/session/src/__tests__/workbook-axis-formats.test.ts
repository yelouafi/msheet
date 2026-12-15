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

it("lock reads and protected writes agree on axis inheritance and explicit-default masks", async () => {
  const {getWorkbookCellLockReadModel} = await import("../workbook-protection");
  const {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} = await import("@msheet/core/protection");
  const seed = createWorkbookSession({rows: 20, cols: 26}, () => {}), document = seed.snapshot().workbook.document(); seed.dispose();
  const loaded = loadWorkbookSession({...document, sheets: {...document.sheets, [sheetId]: {...document.sheets[sheetId],
    columnFormats: [{start: 12, end: 12, format: {locked: false}}],
    protection: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, formatCells: true}},
    cells: [{row: 4, col: 12, data: {content: {kind: "literal", input: "", value: null}, format: {}}}],
  }}}, {}, error => {throw error;});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  const session = loaded.session;
  try {
    session.goTo("M1:M3"); expect(getWorkbookCellLockReadModel(session.snapshot())).toBe("unlocked");
    expect((await session.execute({kind: "cells.write", sheetId, writes: [{row: 2, col: 12, input: "7"}]})).status).toBe("committed");
    session.goTo("M1:N1"); expect(getWorkbookCellLockReadModel(session.snapshot())).toBe("mixed");
    const before = session.snapshot().workbook;
    expect(await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 13, input: "7"}]})).toMatchObject({status: "rejected", code: "worksheetProtected"});
    session.goTo("M5"); expect(getWorkbookCellLockReadModel(session.snapshot())).toBe("locked");
    expect(await session.execute({kind: "cells.write", sheetId, writes: [{row: 4, col: 12, input: "7"}]})).toMatchObject({status: "rejected", code: "worksheetProtected"});
    expect(session.snapshot().workbook).toBe(before);
    expect(session.snapshot().workbook.document().sheets[sheetId].cells).toHaveLength(2);
  } finally {session.dispose();}
});

it("F2 and Enter preserve text-axis values and sources without adding an apostrophe", async () => {
  const seed = createWorkbookSession({rows: 20, cols: 26}, () => {}), document = seed.snapshot().workbook.document(); seed.dispose();
  const loaded = loadWorkbookSession({...document, sheets: {...document.sheets, [sheetId]: {...document.sheets[sheetId],
    columnFormats: [{start: 8, end: 8, format: {displayFormat: "@"}}],
  }}}, {}, error => {throw error;});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  const session = loaded.session;
  try {
    expect((await session.execute({kind: "cells.write", sheetId, writes: ["=1+1", "00123", "TRUE"].map((input, row) => ({row, col: 8, input}))})).status).toBe("committed");
    const before = session.snapshot().workbook.document();
    for (const [address, literal] of [["I1", "=1+1"], ["I2", "00123"], ["I3", "TRUE"]]) {
      session.goTo(address); session.beginEdit();
      expect(session.snapshot().editing?.input).toBe(literal);
      expect(await session.commitEdit()).toMatchObject({status: "unchanged"});
    }
    expect(session.snapshot().workbook.document()).toEqual(before);
    expect([0, 1, 2].map(row => session.snapshot().workbook.cell(sheetId, {row, col: 8}))).toEqual([
      {input: "=1+1", value: "=1+1", source: {kind: "text"}},
      {input: "00123", value: "00123", source: {kind: "text"}},
      {input: "TRUE", value: "TRUE", source: {kind: "text"}},
    ]);
    expect(before.sheets[sheetId].cells).toHaveLength(3);
  } finally {session.dispose();}
});

it.each(["formatting", "all"] as const)("widens each area independently for whole-column %s clear", async mode => {
  const seed = createWorkbookSession({rows: 100, cols: 26}, () => {}), document = seed.snapshot().workbook.document(); seed.dispose();
  const loaded = loadWorkbookSession({...document, sheets: {...document.sheets, [sheetId]: {...document.sheets[sheetId],
    columnFormats: [{start: 2, end: 2, format: {bgColor: "#FFFF00"}}],
  }}}, {}, error => {throw error;});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  const session = loaded.session;
  try {
    await session.execute({kind: "cells.format", sheetId, writes: [{row: 4, col: 4, format: {bold: true}}, {row: 5, col: 4, format: {bold: true}}]});
    await session.selectHeader(sheetId, {kind: "column", index: 2});
    await session.selectCell(sheetId, {row: 4, col: 4}, false, true);
    expect(session.snapshot().selection.ranges).toHaveLength(2);
    const before = session.snapshot().workbook.document();
    expect((await session.clearSelection(mode)).status).toBe("committed");
    const sheet = session.snapshot().workbook.document().sheets[sheetId];
    expect(Object.hasOwn(sheet, "columnFormats")).toBe(false);
    expect(sheet.cells).toEqual([{row: 5, col: 4, data: {content: {kind: "literal", input: "", value: null}, format: {bold: true}}}]);
    expect(session.snapshot().workbook.authoredFormat(sheetId, {row: 4, col: 4})).toBeUndefined();
    expect(session.snapshot().workbook.authoredFormat(sheetId, {row: 5, col: 4})).toEqual({bold: true});
    const after = session.snapshot().workbook.document();
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before);
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after);
  } finally {session.dispose();}
});
it("clears a column header and preserves explicit-default rows through cross-workbook clipboard documents", async () => {
  const seed = createWorkbookSession({rows: 100, cols: 26}, () => {}), document = seed.snapshot().workbook.document(); seed.dispose();
  const loaded = loadWorkbookSession({...document, sheets: {...document.sheets, [sheetId]: {...document.sheets[sheetId],
    columnFormats: [{start: 2, end: 2, format: {bgColor: "#FFFF00"}}], rowFormats: [{start: 4, end: 4, format: {}}],
  }}}, {}, error => {throw error;});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  const source = loaded.session, target = createWorkbookSession({rows: 100, cols: 26}, () => {});
  try {
    source.goTo("C4:C6"); source.copySelection();
    const clipboard = source.exportClipboardDocuments();
    target.goTo("H4");
    expect((await target.pasteClipboardDocuments(clipboard)).status).toBe("committed");
    expect([3, 4, 5].map(row => target.snapshot().workbook.authoredFormat(sheetId, {row, col: 7})))
      .toEqual([{bgColor: "#ffff00"}, undefined, {bgColor: "#ffff00"}]);
    expect(target.snapshot().workbook.document().sheets[sheetId].cells).toHaveLength(2);
    await source.selectHeader(sheetId, {kind: "column", index: 2});
    expect((await source.clearSelection("formatting")).status).toBe("committed");
    expect(Object.hasOwn(source.snapshot().workbook.document().sheets[sheetId], "columnFormats")).toBe(false);
  } finally {source.dispose(); target.dispose();}
});

it.each(["row", "all"] as const)("widens a %s header for Clear Formats", async kind => {
  const seed = createWorkbookSession({rows: 100, cols: 26}, () => {}), document = seed.snapshot().workbook.document(); seed.dispose();
  const loaded = loadWorkbookSession({...document, sheets: {...document.sheets, [sheetId]: {...document.sheets[sheetId],
    columnFormats: [{start: 2, end: 2, format: {bgColor: "#FFFF00"}}],
  }}}, {}, error => {throw error;});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  const session = loaded.session;
  try {
    await session.selectHeader(sheetId, kind === "row" ? {kind, index: 4} : {kind});
    expect((await session.clearSelection("formatting")).status).toBe("committed");
    const sheet = session.snapshot().workbook.document().sheets[sheetId];
    expect(sheet.rowFormats).toEqual(kind === "row" ? [{start: 4, end: 4, format: {}}] : undefined);
    expect(Object.hasOwn(sheet, "columnFormats")).toBe(kind === "row"); expect(sheet.cells).toEqual([]);
  } finally {session.dispose();}
});

it.each(["formatSelection", "toggleTextStyle", "lockCells", "multiArea"] as const)("widens whole-axis Format independently in %s", async producer => {
  const {createWorkbookProtectionCommand} = await import("../workbook-protection");
  const session = createWorkbookSession({rows: 100, cols: 26}, error => {throw error;});
  try {
    await session.selectHeader(sheetId, {kind: "column", index: producer === "lockCells" ? 12 : 2});
    if (producer === "multiArea") {
      await session.selectCell(sheetId, {row: 4, col: 4}, false, true);
      expect(session.snapshot().selection.ranges).toHaveLength(2);
    }
    const before = session.snapshot().workbook.document();
    const outcome = producer === "toggleTextStyle" ? await session.execute({kind: "session.toggleTextStyle", style: "bold"})
      : producer === "lockCells" ? await session.execute(createWorkbookProtectionCommand(session.snapshot(), {kind: "lockCells", locked: false}))
      : await session.formatSelection({bold: true});
    expect(outcome.status).toBe("committed");
    const after = session.snapshot().workbook.document(), sheet = after.sheets[sheetId];
    expect(sheet.columnFormats).toEqual(producer === "lockCells" ? [{start: 12, end: 12, format: {locked: false}}]
      : [{start: 2, end: 2, format: {bold: true}}]);
    expect(sheet.cells).toEqual(producer === "multiArea" ? [{row: 4, col: 4,
      data: {content: {kind: "literal", input: "", value: null}, format: {bold: true}}}] : []);
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before);
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after);
  } finally {session.dispose();}
});
