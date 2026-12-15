import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";

it("strictly native-roundtrips authored number-format source without changing numbers or formulas", async () => {
  const runtime = createWorkbookRuntime({}, error => {throw error;}), sheetId = "sheet-1";
  const displayFormat = "#,##0.00_ ;[Red]\\-#,##0.00\\ ";
  try {
    expect(await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "-296.49"}, {row: 0, col: 1, input: "=A1*2"},
    ]})).toMatchObject({status: "committed"});
    expect(await runtime.execute({kind: "cells.format", sheetId,
      writes: [0, 1].map(col => ({row: 0, col, format: {displayFormat}}))})).toMatchObject({status: "committed"});
    const snapshot = runtime.snapshot(), document = snapshot.document();
    expect(document.sheets[sheetId].cells).toHaveLength(2);
    for (const cell of document.sheets[sheetId].cells) expect(cell.data.format).toEqual({displayFormat});
    const adapter = new RuntimeMsheetFormatAdapter({resultAgreement: "strict"});
    const exported = await adapter.export(document), imported = await adapter.import(exported.bytes);
    expect(exported.diagnostics).toEqual([]);
    expect(imported.diagnostics).toEqual([]);
    expect(imported.document).toEqual(document);
    const loaded = loadWorkbookRuntime(imported.document, {resultAgreement: "strict"}, error => {throw error;});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      const reloaded = loaded.runtime.snapshot();
      expect(reloaded.document()).toEqual(document);
      expect(reloaded.cell(sheetId, {row: 0, col: 0})).toMatchObject({input: "-296.49",
        value: {kind: "number", value: -296.49}, format: {displayFormat}});
      expect(reloaded.cell(sheetId, {row: 0, col: 1})).toMatchObject({input: "=A1*2",
        value: {kind: "number", value: -592.98}, format: {displayFormat}});
    } finally {loaded.runtime.dispose();}
    expect(runtime.snapshot()).toBe(snapshot);
  } finally {runtime.dispose();}
});
