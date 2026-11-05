import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {parseRuntimeXlsxWorkbook} from "../runtime";

it("grows insertion above Sales A2 in the untouched analysis XLSX, retaining all 120 IDs and its shifted total", async () => {
  const fsModule = "node:fs/promises", {readFile} = await import(fsModule);
  const bytes = new Uint8Array(await readFile(new URL("../../../../docs/fixtures/practical-workflows/analysis.xlsx", import.meta.url)));
  const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
  const imported = await parseRuntimeXlsxWorkbook(bytes, options, {timeZoneOffsetMinutes: 0, time: 1000, randomSeed: 42});
  const loaded = loadWorkbookRuntime(imported.document, options, error => {throw error;});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  const runtime = loaded.runtime, adapter = new RuntimeMsheetFormatAdapter(options);
  try {
    const before = runtime.snapshot(), sheet = before.sheets.find(sheet => sheet.name === "Sales")!;
    expect(before.sheets).toHaveLength(2); expect(sheet.rows).toBe(121);
    const ids = before.document().sheets[sheet.id].cells.filter(cell => cell.col === 0 && cell.row > 0).sort((a, b) => a.row - b.row).map(cell => cell.data.content);
    expect(ids).toHaveLength(120);
    expect(new Set(ids.map(content => content.kind === "literal" ? content.value : null)).size).toBe(120);
    const result = await runtime.execute({kind: "sheet.spliceAxis", sheetId: sheet.id, axis: "row", operation: "insert", index: 1, count: 1});
    expect(result.status).toBe("committed"); if (result.status !== "committed") throw Error(JSON.stringify(result));
    const after = runtime.snapshot().document();
    expect(after.sheets[sheet.id].gridRows).toBe(122);
    expect(after.sheets[sheet.id].cells.filter(cell => cell.col === 0 && cell.row > 1).sort((a, b) => a.row - b.row).map(cell => cell.data.content)).toEqual(ids);
    expect(runtime.snapshot().cell(sheet.id, {row: 121, col: 0})?.value).toBe("S0120");
    expect(runtime.snapshot().cell(sheet.id, {row: 2, col: 9})?.value).toEqual({kind: "number", value: expect.closeTo(4355.2, 8)});
    await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
    await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
    const saved = await adapter.export(after), native = await adapter.import(saved.bytes);
    expect(saved.diagnostics).toEqual([]); expect(native.diagnostics).toEqual([]); expect(native.document).toEqual(after);
    const reopened = loadWorkbookRuntime(native.document, options, error => {throw error;});
    expect(reopened.status).toBe("loaded"); if (reopened.status !== "loaded") throw Error(reopened.message);
    try {
      expect(reopened.runtime.snapshot().cell(sheet.id, {row: 121, col: 0})?.value).toBe("S0120");
      expect((await reopened.runtime.execute({kind: "cells.write", sheetId: sheet.id, writes: [{row: 2, col: 3, input: "3"}]})).status).toBe("committed");
      expect(reopened.runtime.snapshot().cell(sheet.id, {row: 2, col: 9})?.value).toEqual({kind: "number", value: expect.closeTo(4362.2, 8)});
    } finally {reopened.runtime.dispose();}
  } finally {runtime.dispose();}
});
