import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {parseRuntimeXlsxWorkbook} from "../runtime";

it("rejects insertion above Sales A2 in the original analysis XLSX, retaining 120 IDs and the exact native document", async () => {
  const fsModule = "node:fs/promises", {readFile} = await import(fsModule);
  const bytes = new Uint8Array(await readFile(new URL("../../../../docs/fixtures/practical-workflows/analysis.xlsx", import.meta.url)));
  const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
  const imported = await parseRuntimeXlsxWorkbook(bytes, options, {time: 1000, randomSeed: 42});
  const loaded = loadWorkbookRuntime(imported.document, options, error => {throw error;});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(loaded.message);
  const runtime = loaded.runtime, adapter = new RuntimeMsheetFormatAdapter(options);
  try {
    const before = runtime.snapshot(), document = before.document(), sheet = before.sheets.find(sheet => sheet.name === "Sales")!;
    expect(before.sheets).toHaveLength(2);
    expect(sheet).toMatchObject({name: "Sales", rows: 121});
    const ids = document.sheets[sheet.id].cells.filter(cell => cell.col === 0 && cell.row > 0).map(cell => cell.data.content);
    expect(ids).toHaveLength(120);
    expect(new Set(ids.map(content => content.kind === "literal" ? content.value : null)).size).toBe(120);
    expect(before.cell(sheet.id, {row: 1, col: 0})?.value).toBe("S0001");
    expect(before.cell(sheet.id, {row: 120, col: 0})?.value).toBe("S0120");
    expect(before.cell(sheet.id, {row: 1, col: 9})?.value).toEqual({kind: "number", value: expect.closeTo(4355.2, 8)});
    const saved = await adapter.export(document);
    expect(saved.diagnostics).toEqual([]);
    expect(await runtime.execute({kind: "sheet.spliceAxis", sheetId: sheet.id, axis: "row", operation: "insert", index: 1, count: 1}))
      .toMatchObject({status: "rejected", code: "invalidStructuralEdit",
        message: "Inserting rows/columns would discard existing cells at the end of the sheet."});
    expect(runtime.snapshot()).toBe(before);
    expect(runtime.snapshot().document()).toStrictEqual(document);
    expect(runtime.snapshot().document().sheets[sheet.id].cells.filter(cell => cell.col === 0 && cell.row > 0).map(cell => cell.data.content)).toEqual(ids);
    expect(runtime.snapshot().cell(sheet.id, {row: 120, col: 0})?.value).toBe("S0120");
    expect(runtime.snapshot().cell(sheet.id, {row: 1, col: 9})?.value).toEqual({kind: "number", value: expect.closeTo(4355.2, 8)});
    const retained = await adapter.export(runtime.snapshot().document());
    expect(retained.diagnostics).toEqual([]); expect(retained.bytes).toEqual(saved.bytes);
    const native = await adapter.import(retained.bytes);
    expect(native.diagnostics).toEqual([]); expect(native.document).toEqual(document);
    const reopened = loadWorkbookRuntime(native.document, options, error => {throw error;});
    expect(reopened.status).toBe("loaded");
    if (reopened.status !== "loaded") throw Error(reopened.message);
    try {
      expect(reopened.runtime.snapshot().document()).toEqual(document);
      expect(reopened.runtime.snapshot().cell(sheet.id, {row: 120, col: 0})?.value).toBe("S0120");
      expect(reopened.runtime.snapshot().cell(sheet.id, {row: 1, col: 9})?.value).toEqual({kind: "number", value: expect.closeTo(4355.2, 8)});
    } finally {reopened.runtime.dispose();}
  } finally {runtime.dispose();}
});
