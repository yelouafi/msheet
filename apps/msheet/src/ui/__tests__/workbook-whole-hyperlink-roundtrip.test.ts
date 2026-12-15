import {expect, it} from "vitest";
import {createWorkbookSession, getWorkbookHyperlinkDestination, loadWorkbookSession} from "@msheet/session";
import {WorkbookInteractionController} from "@msheet/interaction";
import {parseRuntimeXlsxWorkbook, serializeRuntimeXlsxWorkbook} from "@msheet/workbook-xlsx/runtime";

it("follows an XLSX round-tripped scoped whole-name hyperlink through session and interaction", async () => {
  const seed = createWorkbookSession({rows: 10, cols: 30}, error => {throw error;});
  try {
    const sheetId = "sheet-1", scope = {kind: "worksheet" as const, sheetId};
    expect(await seed.dispatchNamedRangeCommand({kind: "createNamedRange", name: "Data", reference: "C:C", scope})).toMatchObject({ok: true});
    expect(await seed.execute({kind: "cells.annotate", sheetId, writes: [{row: 0, col: 0,
      hyperlink: {kind: "namedRange", name: "Data", scope, display: "Columns"}}]})).toMatchObject({status: "committed"});
    const exported = await serializeRuntimeXlsxWorkbook(seed.snapshot().workbook.document());
    const imported = await parseRuntimeXlsxWorkbook(exported.bytes, {}, {timeZoneOffsetMinutes: 0, time: 1000, randomSeed: 42});
    const loaded = loadWorkbookSession(imported.document, {}, error => {throw error;});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(loaded.message);
    const session = loaded.session, controller = new WorkbookInteractionController(session, error => {throw error;});
    try {
      expect(session.snapshot().workbook.sheets).toHaveLength(1);
      expect(session.snapshot().workbook.sheets[0]).toMatchObject({rows: 100, columns: 26});
      expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 0})?.hyperlink).toMatchObject({kind: "range", sheetId,
        range: {start: {row: 0, col: 2}, end: {row: 1048575, col: 2}}});
      const selection = {activeCell: {row: 0, col: 2}, ranges: [
        {start: {row: 0, col: 2}, end: {row: 99, col: 2}, whole: "columns" as const},
      ]};
      expect(getWorkbookHyperlinkDestination(session.snapshot())).toEqual({ok: true, kind: "internal", sheetId, selection});
      const before = session.snapshot();
      expect(controller.handleHyperlinkPointer(sheetId, {row: 0, col: 0}, true)).toEqual({ok: true, kind: "internal", sheetId, selection});
      expect(session.snapshot().selection).toEqual(selection);
      expect(session.snapshot().workbook).toBe(before.workbook);
      expect(session.snapshot().history).toEqual(before.history);
    } finally {controller.dispose(); session.dispose();}
  } finally {seed.dispose();}
});
