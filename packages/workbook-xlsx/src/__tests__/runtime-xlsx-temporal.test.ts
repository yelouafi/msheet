import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {RuntimeWorkbookXlsxAdapter} from "../runtime";
import {readXlsx} from "@msheet/xlsx";

it.each([
  {input: "2026-09-29", kind: "date", pattern: "yyyy-mm-dd"},
  {input: "12:30:15", kind: "time", pattern: "hh:mm:ss"},
  {input: "2026-09-29T12:30:15", kind: "date-time", pattern: "yyyy-mm-dd hh:mm:ss"},
  {input: "12.50%", kind: "percent", pattern: "0.00%"},
])("retains $kind numeric meaning and explicit display format through XLSX", async ({input, kind, pattern}) => {
  const runtime = createWorkbookRuntime({settings: {locale: "en-US", dateOrderPreference: "ymd"}}, () => {});
  try {
    const sheetId = "sheet-1";
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input}]})).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {displayFormat: pattern}}]})).status).toBe(kind === "percent" ? "unchanged" : "committed");
    const before = runtime.snapshot(), cell = before.cell(sheetId, {row: 0, col: 0})!;
    expect(cell.source).toMatchObject(kind === "percent" ? {kind: "number", isPercent: true} : {kind: "temporal", temporalKind: kind});
    const adapter = new RuntimeWorkbookXlsxAdapter({}), exported = await adapter.export(before.document());
    expect(exported.diagnostics).toEqual([{severity: "warning", code: "unsupported-content",
      message: "Custom workbook locale, formula language, input separators, date-entry order, currency preference and workbook name are not preserved in XLSX. Cell values, formulas and explicit cell formats are exported separately."}]);
    const core = await readXlsx(exported.bytes), record = core.workbook.sheets[0].cells[0];
    expect(record.value).toEqual(cell.value);
    expect(core.workbook.styles[record.styleIndex!].numberFormat).toBe(pattern);
    const imported = await adapter.import(exported.bytes);
    expect(imported.diagnostics).toEqual([]);
    const loaded = loadWorkbookRuntime(imported.document, {}, () => {});
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      const restored = loaded.runtime.snapshot().cell(sheetId, {row: 0, col: 0})!;
      expect(restored.value).toEqual(cell.value);
      expect(restored.format?.displayFormat).toBe(pattern);
      expect(restored.source).toMatchObject(kind === "percent" ? {kind: "number", isPercent: true} : {kind: "temporal", temporalKind: kind});
      // Canonical XLSX input spelling may differ; a second interchange must
      // nevertheless preserve the same value and display policy.
      const again = await adapter.import((await adapter.export(loaded.runtime.snapshot().document())).bytes);
      const authored = again.document.sheets[sheetId].cells[0].data;
      expect(authored.content).toMatchObject({kind: "literal", value: cell.value});
      expect(authored.format?.displayFormat).toBe(pattern);
    } finally {loaded.runtime.dispose();}
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});
