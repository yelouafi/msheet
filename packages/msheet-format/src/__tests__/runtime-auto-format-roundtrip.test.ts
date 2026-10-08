import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";

it("checks automatic percent-format ownership across bytes and later edits", async () => {
  const runtime = createWorkbookRuntime({}, error => {throw error;}), sheetId = "sheet-1";
  try {
    expect(await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "20%"}]})).toMatchObject({status: "committed"});
    const before = runtime.snapshot(), source = before.document(), adapter = new RuntimeMsheetFormatAdapter({});
    expect(before.cell(sheetId, {row: 0, col: 0})?.format).toEqual({displayFormat: "0%", displayFormatSource: "auto"});
    const exported = await adapter.export(source), imported = await adapter.import(exported.bytes);
    expect(exported.diagnostics).toEqual([]); expect(imported.document).toEqual(source);
    expect(imported.diagnostics).toEqual([]);
    const loaded = loadWorkbookRuntime(imported.document, {}, error => {throw error;});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      expect(loaded.runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.value).toEqual({kind: "number", value: 0.2});
      expect(await loaded.runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "20"}]})).toMatchObject({status: "committed"});
      expect(loaded.runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.value).toEqual({kind: "number", value: 20});
      expect(loaded.runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.format).toBeUndefined();
    } finally {loaded.runtime.dispose();}
    expect(runtime.snapshot()).toBe(before); expect(before.document()).toEqual(source);
  } finally {runtime.dispose();}
});
