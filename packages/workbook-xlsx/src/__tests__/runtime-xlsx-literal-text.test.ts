import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {readXlsx} from "@msheet/xlsx";
import {RuntimeWorkbookXlsxAdapter} from "../runtime";
import {stateCellToCore} from "../xlsx-codec-cells-styles";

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
      .toMatchObject({formula: {kind: "ordinary", expression: "1+2"}, value: {kind: "number", value: 3}});
  }
});
