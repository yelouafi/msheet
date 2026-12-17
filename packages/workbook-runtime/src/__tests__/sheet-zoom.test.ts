import * as currentRegionReader from "../read-current-region";
import {expect, it, vi} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, exportWorkbookRangeDocument, importWorkbookRangeDocument} from "@msheet/workbook-runtime";
import {decodeDocumentSheetHeaders} from "../features/document-sheet-headers";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";

const budget = () => createCalculationBudget(resolveCalculationLimits());
it("invalidates content identity for history-transparent row dimensions and provenance but shares it for zoom", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {});
  try {
    const before = runtime.snapshot();
    let baseSize: number | null = null;
    runtime.attachRowHeightResolver(() => ({updates: [{sheetId: "sheet-1", writes: [{index: 0, size: 52}]}],
      automaticRows: [{sheetId: "sheet-1", row: 0, baseSize, size: 52}]}));
    expect(await runtime.refreshRowHeights().result).toMatchObject({status: "committed", commit: {historyTransparent: true}});
    const measured = runtime.snapshot();
    expect(measured.contentIdentity).not.toBe(before.contentIdentity);
    expect(measured.sheet("sheet-1").rowHeights).toEqual({0: 52});
    expect(before.sheet("sheet-1").rowHeights).toEqual({});
    expect(await runtime.execute({kind: "sheet.setZoom", sheetId: "sheet-1", zoom: 110})).toMatchObject({status: "committed", commit: {historyTransparent: true}});
    const zoomed = runtime.snapshot();
    expect(zoomed.contentIdentity).toBe(measured.contentIdentity);
    expect(zoomed.sheet("sheet-1").zoom).toBe(110);
    // Provenance is runtime content outside the sheet's exempt fields, even
    // when the published dimensions themselves stay the same.
    baseSize = 24;
    expect(await runtime.refreshRowHeights().result).toMatchObject({status: "committed", commit: {historyTransparent: true}});
    const refreshed = runtime.snapshot();
    expect(refreshed.contentIdentity).not.toBe(zoomed.contentIdentity);
    expect(refreshed.sheet("sheet-1").rowHeights).toEqual({0: 52});
    expect(refreshed.document().results.automaticRows).toEqual([{sheetId: "sheet-1", row: 0, baseSize: 24, size: 52}]);
    expect(refreshed.document().sheetOrder).toEqual(["sheet-1"]);
  } finally {runtime.dispose();}
});
it.each([9, 401, 85.5, "80", null, NaN, Infinity, {}, []])("rejects invalid native zoom %j", zoom => {
  const seed = createWorkbookRuntime({rows: 5, cols: 5}, () => {});
  const document = seed.snapshot().document(); seed.dispose();
  const sheets = {...document.sheets, "sheet-1": {...document.sheets["sheet-1"], zoom}};
  expect(() => decodeDocumentSheetHeaders(sheets, ["sheet-1"], null, budget())).toThrow("Invalid document sheet zoom.");
  const loaded = loadWorkbookRuntime({...document, sheets}, {}, () => {});
  expect(loaded.status).toBe("rejected");
});
it.each([undefined, 100, 10, 80, 400])("canonicalizes native zoom %s and publishes its effective value", zoom => {
  const seed = createWorkbookRuntime({rows: 5, cols: 5}, () => {});
  const document = seed.snapshot().document(); seed.dispose();
  const input = {...document, sheets: {...document.sheets, "sheet-1": {...document.sheets["sheet-1"],
    ...(zoom === undefined ? {} : {zoom})}}};
  const loaded = loadWorkbookRuntime(input, {}, error => {throw error;});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  try {
    const output = loaded.runtime.snapshot().document();
    expect(output.sheetOrder).toEqual(["sheet-1"]);
    if (zoom === undefined || zoom === 100) {
      expect(output.sheets["sheet-1"]).not.toHaveProperty("zoom");
      expect(loaded.runtime.snapshot().sheet("sheet-1").zoom).toBe(100);
    } else {
      expect(output.sheets["sheet-1"].zoom).toBe(zoom);
      expect(loaded.runtime.snapshot().sheet("sheet-1").zoom).toBe(zoom);
    }
  } finally {loaded.runtime.dispose();}
});
it("duplicates stored zoom and leaves new sheets at the absent default", async () => {
  const seed = createWorkbookRuntime({rows: 5, cols: 5}, () => {});
  const document = seed.snapshot().document(); seed.dispose();
  const loaded = loadWorkbookRuntime({...document, sheets: {...document.sheets,
    "sheet-1": {...document.sheets["sheet-1"], zoom: 80}}}, {}, error => {throw error;});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  const runtime = loaded.runtime;
  try {
    expect((await runtime.execute({kind: "sheet.duplicate", sheetId: "sheet-1", beforeSheetId: null})).status).toBe("committed");
    expect((await runtime.execute({kind: "sheet.create", name: "New"})).status).toBe("committed");
    const output = runtime.snapshot().document();
    expect(output.sheetOrder).toEqual(["sheet-1", "sheet-2", "sheet-3"]);
    expect(output.sheets["sheet-2"].zoom).toBe(80);
    expect(runtime.snapshot().sheet("sheet-2").zoom).toBe(80);
    expect(output.sheets["sheet-3"]).not.toHaveProperty("zoom");
    expect(runtime.snapshot().sheet("sheet-3").zoom).toBe(100);
  } finally {runtime.dispose();}
});

it("keeps worksheet zoom out of range clipboard payloads and preserves both zooms through paste, move, undo and redo", async () => {
  const seed = createWorkbookRuntime({rows: 5, cols: 5}, () => {});
  let document;
  try {
    expect((await seed.execute({kind: "sheet.create", name: "Target"})).status).toBe("committed");
    document = seed.snapshot().document();
  } finally {seed.dispose();}
  const loaded = loadWorkbookRuntime({...document, sheets: {
    ...document.sheets,
    "sheet-1": {...document.sheets["sheet-1"], zoom: 80},
    "sheet-2": {...document.sheets["sheet-2"], zoom: 125},
  }}, {}, error => {throw error;});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  const runtime = loaded.runtime;
  const assertZooms = () => {
    const snapshot = runtime.snapshot(), output = snapshot.document();
    expect(output.sheetOrder).toEqual(["sheet-1", "sheet-2"]);
    expect(Object.keys(output.sheets)).toHaveLength(2);
    expect(output.sheets["sheet-1"].zoom).toBe(80);
    expect(output.sheets["sheet-2"].zoom).toBe(125);
    expect(snapshot.sheet("sheet-1").zoom).toBe(80);
    expect(snapshot.sheet("sheet-2").zoom).toBe(125);
  };
  const start = {row: 0, col: 0}, targetStart = {row: 1, col: 1}, range = {start, end: start};
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{...start, input: "42"}]})).status).toBe("committed");
    const payload = exportWorkbookRangeDocument(runtime.snapshot().captureRange("sheet-1", range));
    expect(payload).not.toHaveProperty("zoom");
    expect(payload.sheet).not.toHaveProperty("zoom");
    expect(payload.sheet.cells).toHaveLength(1);
    const source = importWorkbookRangeDocument(JSON.parse(JSON.stringify(payload)));
    const pasted = await runtime.execute({kind: "range.paste", source, targetSheetId: "sheet-2", targetStart});
    expect(pasted.status).toBe("committed"); if (pasted.status !== "committed") throw Error("Expected paste");
    assertZooms();
    expect(runtime.snapshot().cell("sheet-1", start)?.value).toEqual({kind: "number", value: 42});
    expect(runtime.snapshot().cell("sheet-2", targetStart)?.value).toEqual({kind: "number", value: 42});
    expect((await runtime.restore(pasted.commit.history, "undo")).status).toBe("committed");
    assertZooms();
    expect(runtime.snapshot().cell("sheet-1", start)?.value).toEqual({kind: "number", value: 42});
    expect(runtime.snapshot().cell("sheet-2", targetStart)).toBeUndefined();
    expect((await runtime.restore(pasted.commit.history, "redo")).status).toBe("committed");
    assertZooms();
    expect(runtime.snapshot().cell("sheet-2", targetStart)?.value).toEqual({kind: "number", value: 42});
    const moved = await runtime.execute({kind: "range.move", sourceSheetId: "sheet-1", targetSheetId: "sheet-2",
      sourceRange: range, targetStart: {row: 2, col: 2}});
    expect(moved.status).toBe("committed"); if (moved.status !== "committed") throw Error("Expected move");
    assertZooms();
    expect(runtime.snapshot().cell("sheet-1", start)).toBeUndefined();
    expect(runtime.snapshot().cell("sheet-2", {row: 2, col: 2})?.value).toEqual({kind: "number", value: 42});
    expect((await runtime.restore(moved.commit.history, "undo")).status).toBe("committed");
    assertZooms();
    expect(runtime.snapshot().cell("sheet-1", start)?.value).toEqual({kind: "number", value: 42});
    expect(runtime.snapshot().cell("sheet-2", {row: 2, col: 2})).toBeUndefined();
    expect((await runtime.restore(moved.commit.history, "redo")).status).toBe("committed");
    assertZooms();
    expect(runtime.snapshot().cell("sheet-1", start)).toBeUndefined();
    expect(runtime.snapshot().cell("sheet-2", {row: 2, col: 2})?.value).toEqual({kind: "number", value: 42});
  } finally {runtime.dispose();}
});

it("shares semantic cache identity only for exempt presentation changes and exports current metadata", async () => {
  const currentRegionRead = vi.spyOn(currentRegionReader, "readCurrentRegion");
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {}), sheetId = "sheet-1", cell = {row: 0, col: 0};
  try {
    await runtime.execute({kind: "cells.write", sheetId, writes: [{...cell, input: "0"}]});
    const before = runtime.snapshot(), stored = before.cell(sheetId, cell), region = before.currentRegion(sheetId, cell);
    const borders = before.resolvedBorders(sheetId), merge = before.mergeOptions(sheetId, {start: cell, end: cell});
    currentRegionRead.mockClear();
    for (const zoom of [110, 125]) {
      expect((await runtime.execute({kind: "sheet.setZoom", sheetId, zoom})).status).toBe("committed");
      const snapshot = runtime.snapshot();
      expect(snapshot).not.toBe(before);
      expect(snapshot.contentIdentity).toBe(before.contentIdentity);
      expect(snapshot.cell(sheetId, cell)).toBe(stored);
      expect(snapshot.currentRegion(sheetId, cell)).toBe(region);
      expect(currentRegionRead).not.toHaveBeenCalled();
      expect(snapshot.resolvedBorders(sheetId)).toBe(borders);
      expect(snapshot.mergeOptions(sheetId, {start: cell, end: cell})).toBe(merge);
      expect(snapshot.document().sheets[sheetId].zoom).toBe(zoom);
      expect((await snapshot.documentAsync(async () => {})).sheets[sheetId].zoom).toBe(zoom);
      expect(snapshot.serializationReadModel().document().sheets[sheetId].zoom).toBe(zoom);
    }
    expect(before.sheet(sheetId).zoom).toBe(100);
    expect(before.document().sheets[sheetId].zoom).toBeUndefined();
    const zoomed = runtime.snapshot();
    await runtime.execute({kind: "sheet.setGridlines", sheetId, visible: false});
    const changed = runtime.snapshot();
    expect(changed.contentIdentity).not.toBe(zoomed.contentIdentity);
    expect(changed.sheet(sheetId).showGridlines).toBe(false);
    expect(changed.document().sheetOrder).toEqual(["sheet-1"]);
  } finally {runtime.dispose(); currentRegionRead.mockRestore();}
});
