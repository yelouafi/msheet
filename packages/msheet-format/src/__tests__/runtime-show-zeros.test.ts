import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter} from "../runtime-msheet-adapter";
it.each([undefined, true, false])("preserves absent and explicit showZeros=%s through native bytes", async showZeros => {
  const seed = createWorkbookRuntime({rows: 5, cols: 5}, () => {});
  const document = seed.snapshot().document(); seed.dispose();
  const input = {...document, sheets: {...document.sheets, "sheet-1": {...document.sheets["sheet-1"],
    ...(showZeros === undefined ? {} : {showZeros})}}};
  const loaded = loadWorkbookRuntime(input, {}, error => {throw error;});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  try {
    const adapter = new RuntimeMsheetFormatAdapter({});
    const saved = await adapter.export(loaded.runtime.snapshot().document());
    expect(saved.diagnostics).toEqual([]);
    const reopened = await adapter.import(saved.bytes);
    expect(reopened.diagnostics).toEqual([]);
    expect(reopened.document.sheetOrder).toEqual(["sheet-1"]);
    expect(reopened.document).toEqual(input);
    const restored = loadWorkbookRuntime(reopened.document, {}, error => {throw error;});
    expect(restored.status).toBe("loaded"); if (restored.status !== "loaded") throw Error(restored.message);
    try {expect(restored.runtime.snapshot().sheet("sheet-1").showZeros).toBe(showZeros !== false);}
    finally {restored.runtime.dispose();}
  } finally {loaded.runtime.dispose();}
});
