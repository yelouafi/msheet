import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, exportWorkbookRangeDocument, importWorkbookRangeDocument} from "@msheet/workbook-runtime";
import {decodeDocumentSheetHeaders} from "../features/document-sheet-headers";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";

const budget = () => createCalculationBudget(resolveCalculationLimits());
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
