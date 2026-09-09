import {expect, it} from "vitest";
import {DEFAULT_WORKSHEET_PRINT_SETTINGS} from "@msheet/core/print-settings";
import type {WorksheetPrintSettings} from "@msheet/core/types";
import {createWorkbookSession, loadWorkbookSession, type WorkbookSession, type WorkbookSessionCommand} from "../../workbook-session";
import {createWorkbookPrintSettingsCommand, getWorkbookPrintSettings} from "../../workbook-print-settings";
import {getWorkbookPrintReadModel} from "../../workbook-print-read-model";

const sheetId = "sheet-1";
async function commit(session: WorkbookSession, command: WorkbookSessionCommand) {
  const before = session.snapshot().workbook.document();
  const result = await session.execute(command);
  expect(result.status, JSON.stringify(result)).toBe("committed");
  const after = session.snapshot().workbook.document();
  expect((await session.undo())?.status).toBe("committed");
  expect(session.snapshot().workbook.document()).toEqual(before);
  expect((await session.redo())?.status).toBe("committed");
  expect(session.snapshot().workbook.document()).toEqual(after);
  const loaded = loadWorkbookSession(JSON.parse(JSON.stringify(after)), {}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
  try {expect(loaded.session.snapshot().workbook.document()).toEqual(after);}
  finally {loaded.session.dispose();}
}
const set = (session: WorkbookSession, settings: Partial<WorksheetPrintSettings>) => commit(session,
  createWorkbookPrintSettingsCommand(session.snapshot(), {kind: "setActiveSheetPrintSettings", settings}));

it("persists settings per sheet and supplies defaults for missing document settings", async () => {
  const session = createWorkbookSession({}, () => {});
  try {
    expect((await session.createSheet("Sheet2")).status).toBe("committed");
    const secondSheetId = session.snapshot().activeSheetId;
    expect(getWorkbookPrintSettings(session.snapshot(), sheetId)).toEqual(DEFAULT_WORKSHEET_PRINT_SETTINGS);
    const settings: WorksheetPrintSettings = {
      orientation: "landscape", paperSize: {kind: "preset", id: "letter"},
      margins: {kind: "preset", id: "narrow"}, scaling: {kind: "fit-width"},
      printGridlines: true, printHeadings: false,
      printArea: [{start: {row: 1, col: 1}, end: {row: 8, col: 5}}],
      manualRowBreaks: [4, 8], manualColumnBreaks: [3],
      repeatRows: {start: 0, end: 1}, repeatColumns: {start: 0, end: 0},
      headerFooter: {header: {left: {kind: "workbook-name"}}, footer: {center: {kind: "page-number"}}},
    };
    // The session merges partial settings; the published document carries the complete value.
    const {printHeadings: _headings, ...patch} = settings;
    await set(session, patch);
    const saved = JSON.parse(JSON.stringify(session.snapshot().workbook.document()));
    expect(saved.sheets[secondSheetId].printSettings).toEqual(settings);
    // Omitted settings are legal in the new document schema as well as in legacy saves.
    delete saved.sheets[sheetId].printSettings;
    const loaded = loadWorkbookSession(saved, {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {
      expect(getWorkbookPrintSettings(loaded.session.snapshot(), secondSheetId)).toEqual(settings);
      expect(getWorkbookPrintSettings(loaded.session.snapshot(), sheetId)).toEqual(DEFAULT_WORKSHEET_PRINT_SETTINGS);
      expect(loaded.session.snapshot().workbook.document()).toEqual(saved);
    } finally {loaded.session.dispose();}
  } finally {session.dispose();}
});

it("tracks print areas, manual breaks, and repeating titles through structural edits", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  const settings = () => getWorkbookPrintSettings(session.snapshot());
  const splice = (axis: "row" | "column", operation: "insert" | "delete", index: number, count: number) =>
    commit(session, {kind: "sheet.spliceAxis", sheetId, axis, operation, index, count});
  try {
    await set(session, {
      printArea: [{start: {row: 2, col: 1}, end: {row: 5, col: 3}}],
      manualRowBreaks: [2, 5], manualColumnBreaks: [1, 3],
      repeatRows: {start: 2, end: 5}, repeatColumns: {start: 1, end: 3},
    });
    await splice("row", "insert", 4, 2);
    expect(settings().printArea).toEqual([{start: {row: 2, col: 1}, end: {row: 7, col: 3}}]);
    expect(settings().manualRowBreaks).toEqual([2, 7]);
    expect(settings().repeatRows).toEqual({start: 2, end: 7});
    await splice("column", "delete", 1, 3);
    // Empty authored collections remain explicit; print consumers treat these as no print area.
    expect(settings().printArea).toEqual([]);
    expect(settings().manualColumnBreaks).toEqual([1]);
    expect(settings().repeatColumns).toBeUndefined();
    await splice("row", "delete", 2, 1);
    expect(settings().manualRowBreaks).toEqual([2, 6]);
    expect(settings().repeatRows).toEqual({start: 2, end: 6});
    // Prove the representation difference preserves the used-region fallback.
    await commit(session, {kind: "cells.write", sheetId, writes: [{row: 9, col: 4, input: "Print me"}]});
    const withEmpty = getWorkbookPrintReadModel(session.snapshot());
    expect(withEmpty.sheets[0].regions).toEqual([{topLeft: {row: 9, col: 4}, bottomRight: {row: 9, col: 4}}]);
    expect(withEmpty.sheets[0].cells).toMatchObject([{row: 9, col: 4, text: "Print me"}]);
    await commit(session, createWorkbookPrintSettingsCommand(session.snapshot(), {kind: "clearPrintArea"}));
    expect(settings().printArea).toBeUndefined();
    const withoutArea = getWorkbookPrintReadModel(session.snapshot());
    expect(withoutArea.sheets[0].regions).toEqual(withEmpty.sheets[0].regions);
    expect(withoutArea.sheets[0].cells).toEqual(withEmpty.sheets[0].cells);
  } finally {session.dispose();}
});
