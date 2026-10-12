import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {RuntimeMsheetFormatAdapter} from "../runtime-msheet-adapter";

it("native save and strict reload retain typed error literals without source metadata", async () => {
  const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS, resultAgreement: "strict" as const};
  const runtime = createWorkbookRuntime(options, error => {throw error;});
  const sheetId = "sheet-1", origin = {row: 0, col: 0};
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
      {...origin, input: "#n/a"}, {row: 0, col: 1, input: "=ISNA(A1)"},
    ]})).status).toBe("committed");
    const before = runtime.snapshot().document();
    expect(before.sheets[sheetId].cells).toHaveLength(2);
    expect(before.results.cells[sheetId]).toHaveLength(2);
    expect(before.sheets[sheetId].cells[0].data.content).toEqual({kind: "literal", input: "#N/A", value: {kind: "error", type: "#N/A"}});
    const adapter = new RuntimeMsheetFormatAdapter(options);
    const exported = await adapter.export(before);
    expect(exported.diagnostics).toEqual([]);
    const imported = await adapter.import(exported.bytes);
    expect(imported.diagnostics).toEqual([]);
    expect(imported.document).toEqual(before);
    const loaded = loadWorkbookRuntime(imported.document, options, error => {throw error;});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw new Error(loaded.message);
    try {
      const snapshot = loaded.runtime.snapshot();
      expect(snapshot.document()).toEqual(before);
      expect(snapshot.cell(sheetId, origin)).toMatchObject({input: "#N/A", value: {kind: "error", type: "#N/A"}});
      expect(snapshot.cell(sheetId, origin)?.source).toBeUndefined();
      expect(snapshot.cellEditorInput(sheetId, origin)).toBe("#N/A");
      expect(snapshot.cell(sheetId, {row: 0, col: 1})?.value).toBe(true);
      expect(loaded.report.changedCells).toBe(0);
      expect(loaded.report.semanticsChanged).toBe(false);
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});
