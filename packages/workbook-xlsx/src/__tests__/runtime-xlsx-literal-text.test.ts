import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {readXlsx} from "@msheet/xlsx";
import {RuntimeWorkbookXlsxAdapter} from "../runtime";
import {stateCellToCore} from "../xlsx-codec-cells-styles";
import {readOoxmlArchive} from "@msheet/ooxml";

it("exports typed NA as an XLSX error cell and reimports the same literal", async () => {
  const runtime = createWorkbookRuntime({}, error => {throw error;});
  const sheetId = "sheet-1", origin = {row: 0, col: 0};
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{...origin, input: "#n/a"}]})).status).toBe("committed");
    const adapter = new RuntimeWorkbookXlsxAdapter({});
    const exported = await adapter.export(runtime.snapshot().document());
    expect(exported.diagnostics).toEqual([]);
    const archive = await readOoxmlArchive(exported.bytes);
    const xml = new TextDecoder().decode(archive.parts.get("xl/worksheets/sheet1.xml"));
    expect(xml).toMatch(/<c\b[^>]*\br="A1"[^>]*\bt="e"[^>]*><v>#N\/A<\/v><\/c>/);
    const decoded = await readXlsx(exported.bytes);
    expect(decoded.workbook.sheets).toHaveLength(1);
    expect(decoded.workbook.sheets[0].cells).toEqual([{row: 0, col: 0, value: {kind: "error", value: "#N/A"}}]);
    const imported = await adapter.import(exported.bytes);
    expect(imported.diagnostics).toEqual([]);
    expect(imported.document.sheets[sheetId].cells).toHaveLength(1);
    expect(imported.document.sheets[sheetId].cells[0].data.content).toEqual({kind: "literal", input: "#N/A", value: {kind: "error", type: "#N/A"}});
    const loaded = loadWorkbookRuntime(imported.document, {}, error => {throw error;});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw new Error(loaded.message);
    try {
      expect(loaded.runtime.snapshot().cell(sheetId, origin)).toMatchObject({input: "#N/A", value: {kind: "error", type: "#N/A"}});
      expect(loaded.runtime.snapshot().cell(sheetId, origin)?.source).toBeUndefined();
      expect(loaded.runtime.snapshot().cellEditorInput(sheetId, origin)).toBe("#N/A");
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});

it.each([false, true])("preserves formula-looking literal text with explicitSource=%s", async explicitSource => {
  const runtime = createWorkbookRuntime({}, () => {});
  const base = runtime.snapshot().document();
  const texts = ["=1+2", "  =SUM(A1)", "=not a formula"];
  const cells = texts.map((input, row) => ({row, col: 0, data: {
    content: {kind: "literal" as const, input, value: input, ...(explicitSource ? {source: {kind: "text" as const}} : {})},
  }}));
  const document = {...base, sheets: {...base.sheets, "sheet-1": {...base.sheets["sheet-1"], cells}}};
  // The hand-built document has no literal caches, which a strict load counts as differences; recompute opens it as saved.
  const loaded = loadWorkbookRuntime(document, {resultAgreement: "recompute"}, () => {});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  try {
    const before = loaded.runtime.snapshot(), beforeDocument = before.document();
    const adapter = new RuntimeWorkbookXlsxAdapter({});
    const exported = await adapter.export(before.document());
    expect(exported.diagnostics).toEqual([]);
    const decoded = await readXlsx(exported.bytes);
    for (const [row, text] of texts.entries()) {
      const cell = decoded.workbook.sheets[0].cells.find(cell => cell.row === row && cell.col === 0)!;
      expect(cell.formula).toBeUndefined();
      expect(cell.value).toEqual({kind: "string", value: text});
    }
    const imported = await adapter.import(exported.bytes);
    for (const [row, text] of texts.entries()) expect(imported.document.sheets["sheet-1"].cells.find(cell => cell.row === row)!.data.content)
      .toMatchObject({kind: "literal", input: text, value: text});
    expect(loaded.runtime.snapshot()).toBe(before);
    expect(before.document()).toEqual(beforeDocument);
  } finally {loaded.runtime.dispose(); runtime.dispose();}
});

// The shared codec still accepts historical formula cells without source metadata.
// Runtime exports have stronger content ownership and must bypass that fallback.
it("honors explicit text while retaining legacy formula inference", () => {
  expect(stateCellToCore({input: "=1+2", value: "=1+2", source: {kind: "text"}}, 0, 0, 0))
    .toEqual({row: 0, col: 0, value: {kind: "string", value: "=1+2"}});
  for (const source of [undefined, {kind: "formula" as const}]) {
    expect(stateCellToCore({input: "=1+2", value: {kind: "number", value: 3}, source}, 0, 0, 0))
      .toMatchObject({formula: {kind: "dynamic-array", expression: "1+2", reference: "A1"}, value: {kind: "number", value: 3}});
  }
});
