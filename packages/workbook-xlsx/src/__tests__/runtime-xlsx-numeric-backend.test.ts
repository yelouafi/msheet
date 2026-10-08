import {expect, it} from "vitest";
import {numberBackend} from "@msheet/core/numeric";
import {createWorkbookRuntime, loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {RuntimeWorkbookXlsxAdapter} from "../runtime";
import {parseXlsxWorkbook} from "../index";

it("retains the supplied numeric semantics for XLSX export validation and import recalculation", async () => {
  const numericBackend = {...numberBackend, add: (a: Parameters<typeof numberBackend.add>[0], b: Parameters<typeof numberBackend.add>[1]) => numberBackend.fromNumber(a.value + b.value + 10)};
  const options = {numericBackend}, runtime = createWorkbookRuntime(options, () => {});
  const adapter = new RuntimeWorkbookXlsxAdapter(options);
  // The adapter must capture methods at construction, before deferred file work.
  numericBackend.add = numberBackend.add;
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=1+2"}]})).status).toBe("committed");
    const original = runtime.snapshot().document();
    const exported = await adapter.export(original);
    const legacy = await parseXlsxWorkbook(exported.bytes);
    expect(legacy.document.sheets[legacy.document.sheetOrder[0]].cells["0,0"].value).toEqual({kind: "number", value: 13});
    const imported = await adapter.import(exported.bytes), id = imported.document.sheetOrder[0];
    expect(imported.document.results.cells[id].find(cell => cell.row === 0 && cell.col === 0)?.data.value).toEqual({kind: "number", value: 13});
    expect(loadWorkbookRuntime(imported.document, {}, () => {}).status).toBe("rejected");
    expect(runtime.snapshot().document()).toEqual(original);
  } finally {runtime.dispose();}
});
