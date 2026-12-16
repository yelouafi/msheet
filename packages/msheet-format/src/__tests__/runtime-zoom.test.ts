import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter} from "../runtime-msheet-adapter";
import {readNativeTestFile} from "./helpers/native-test-file";

it.each([undefined, 80])("round-trips native zoom %s without materializing the default", async zoom => {
  const seed = createWorkbookRuntime({rows: 5, cols: 5}, () => {});
  const document = seed.snapshot().document(); seed.dispose();
  const input = {...document, sheets: {...document.sheets, "sheet-1": {...document.sheets["sheet-1"],
    ...(zoom === undefined ? {} : {zoom})}}};
  const loaded = loadWorkbookRuntime(input, {}, error => {throw error;});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  try {
    const adapter = new RuntimeMsheetFormatAdapter({});
    const saved = await adapter.export(loaded.runtime.snapshot().document());
    expect(saved.diagnostics).toEqual([]);
    const envelope = JSON.parse(await readNativeTestFile(saved.bytes));
    expect(Object.keys(envelope.document.sheets)).toEqual(["sheet-1"]);
    if (zoom === undefined) expect(envelope.document.sheets["sheet-1"]).not.toHaveProperty("zoom");
    else expect(envelope.document.sheets["sheet-1"].zoom).toBe(80);
    const reopened = await adapter.import(saved.bytes);
    expect(reopened.diagnostics).toEqual([]);
    expect(reopened.document.sheetOrder).toEqual(["sheet-1"]);
    expect(reopened.document).toEqual(input);
    if (zoom === undefined) expect(reopened.document.sheets["sheet-1"]).not.toHaveProperty("zoom");
    else expect(reopened.document.sheets["sheet-1"].zoom).toBe(80);
    const restored = loadWorkbookRuntime(reopened.document, {}, error => {throw error;});
    expect(restored.status).toBe("loaded"); if (restored.status !== "loaded") throw Error(restored.message);
    try {expect(restored.runtime.snapshot().sheet("sheet-1").zoom).toBe(zoom === undefined ? 100 : 80);}
    finally {restored.runtime.dispose();}
  } finally {loaded.runtime.dispose();}
});
