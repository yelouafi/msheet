import {afterEach, expect, it, vi} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {RuntimeMsheetFormatAdapter} from "../runtime-msheet-adapter";
import {decodeNativeDocumentV5, encodeNativeDocumentV5} from "../native-document-v5";
import {gzipNativeTestFile} from "./helpers/native-test-file";

afterEach(() => {vi.useRealTimers(); vi.unstubAllEnvs();});
it("native bytes preserve workbook and per-cell offsets when opened in another zone", async () => {
  vi.stubEnv("TZ", "America/Los_Angeles");
  vi.useFakeTimers({toFake: ["Date"]}); vi.setSystemTime(new Date("2027-01-01T00:30:00Z"));
  expect(new Date().getTimezoneOffset()).toBe(480);
  const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS, resultAgreement: "strict" as const};
  const runtime = createWorkbookRuntime({...options, settings: {locale: "fr-FR"}}, error => {throw error;});
  try {
    expect(await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
      {row: 0, col: 0, input: '=DATEVALUE("1/2")'}, {row: 1, col: 0, input: '=DATEVALUE("1-Feb")'},
      {row: 2, col: 0, input: "=TODAY()"},
    ]})).toMatchObject({status: "committed"});
    const saved = runtime.snapshot().document(), adapter = new RuntimeMsheetFormatAdapter(options);
    const {bytes} = await adapter.export(saved);
    vi.stubEnv("TZ", "Europe/Paris");
    expect(new Date().getTimezoneOffset()).toBe(-60);
    const imported = await adapter.import(bytes);
    expect(imported.diagnostics).toEqual([]);
    expect(imported.document).toEqual(saved);
    expect(imported.document.results.evaluation.timeZoneOffsetMinutes).toBe(-480);
    expect(imported.document.results.formulaEvaluations["sheet-1"].map(cell => cell.data.timeZoneOffsetMinutes)).toEqual([-480, -480, -480]);
    const loaded = loadWorkbookRuntime(imported.document, options, error => {throw error;});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw new Error(loaded.message);
    try {
      expect([0, 1, 2].map(row => loaded.runtime.snapshot().cell("sheet-1", {row, col: 0})?.value)).toEqual([
        {kind: "number", value: 46054}, {kind: "number", value: 46054}, {kind: "number", value: 46387},
      ]);
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});
it.each([undefined, 1.5, 1081, -1081, Infinity, "60"])("native import rejects offset %s before publication", async offset => {
  const runtime = createWorkbookRuntime({}, error => {throw error;});
  try {
    expect(await runtime.execute({kind: "cells.edit", sheetId: "sheet-1", row: 0, col: 0, input: "=1"})).toMatchObject({status: "committed"});
    for (const target of ["workbook", "cell"]) {
      const wire = JSON.parse(JSON.stringify(encodeNativeDocumentV5(runtime.snapshot().document()))) as any;
      const input = target === "workbook" ? wire.results.evaluation : wire.results.formulaEvaluations["sheet-1"].pairs[0];
      if (offset === undefined) delete input.timeZoneOffsetMinutes;
      else input.timeZoneOffsetMinutes = offset;
      // Shape/finite checks belong to the codec; minute bounds belong to runtime decode.
      if (target === "cell" && (offset === undefined || typeof offset !== "number" || !Number.isFinite(offset)))
        expect(() => decodeNativeDocumentV5(wire)).toThrow();
      const bytes = await gzipNativeTestFile(JSON.stringify({format: "msheet", version: 5, document: wire}));
      await expect(new RuntimeMsheetFormatAdapter({}).import(bytes)).rejects.toMatchObject({code: "invalid-document"});
    }
  } finally {runtime.dispose();}
});
