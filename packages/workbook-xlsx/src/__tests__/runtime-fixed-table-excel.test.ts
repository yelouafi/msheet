import {expect, it} from "vitest";
import {readXlsx, writeXlsx} from "@msheet/xlsx";
import {loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {RuntimeWorkbookXlsxAdapter} from "../runtime-workbook-xlsx-adapter";
const adapter = new RuntimeWorkbookXlsxAdapter({});
async function fixture() {
  const module = "node:fs/promises", {readFile} = await import(module);
  return new Uint8Array(await readFile(new URL("../../test-data/color-themes/fixed-table-excel-resaved.xlsx", import.meta.url)));
}
it("recognizes actual Excel-resaved fixed table definitions and preserves linked font0 and tinted G2 through native and palette continuation", async () => {
  const bytes = await fixture(), {workbook} = await readXlsx(bytes);
  expect(workbook.customTableStyles).toHaveLength(1);
  const style = workbook.customTableStyles![0];
  expect(style).toMatchObject({name: "MsheetFixedTable", pivot: false, table: true});
  expect(style.elements.map(item => [item.type, item.size, workbook.differentialStyles![item.differentialStyleIndex!]])).toEqual([
    ["headerRow", undefined, {fillColor: "#1f5f7a", font: {bold: true, color: "#ffffff"}}],
    ["totalRow", undefined, {fillColor: "#f3f6f8", border: {top: {style: "thin", color: "#4472c4"}}}],
    ["firstColumn", undefined, {fillColor: "#e5f2f7", font: {bold: true}}],
    ["lastColumn", undefined, {fillColor: "#e5f2f7", font: {bold: true}}],
    ["firstRowStripe", undefined, {fillColor: "#eef7fb"}],
    ["firstColumnStripe", undefined, {fillColor: "#f7fbfd"}],
    ["firstHeaderCell", undefined, {fillColor: "#1f5f7a", font: {bold: true, color: "#ffffff"}}],
    ["lastHeaderCell", undefined, {fillColor: "#1f5f7a", font: {bold: true, color: "#ffffff"}}],
    ["firstTotalCell", undefined, {fillColor: "#f3f6f8", font: {bold: true}}],
    ["lastTotalCell", undefined, {fillColor: "#f3f6f8"}],
  ]);
  const imported = await adapter.import(bytes), {document} = imported;
  expect(imported.diagnostics.filter(item => /table theme colors/.test(item.message))).toEqual([]);
  expect(document.defaultTextColor).toEqual({kind: "theme", slot: "dk1"});
  expect(document.colorTheme?.colors.accent1).toBe("#4472c4");
  const tables = Object.values(document.tables), id = document.sheetOrder[0];
  expect(tables).toHaveLength(1);
  expect(tables[0].style).toEqual({showHeaderRow: true, showFilterButtons: true, bandedRows: true, bandedColumns: true, firstColumn: true, lastColumn: true});
  expect(document.sheets[id].cells).toHaveLength(32);
  expect(document.sheets[id].cells.find(cell => cell.row === 1 && cell.col === 6)?.data.format?.bgColor).toEqual({kind: "theme", slot: "accent1", tint: 0.499984740745262});
  const native = new RuntimeMsheetFormatAdapter({}), saved = await native.export(document), reopened = await native.import(saved.bytes);
  expect(reopened.document).toEqual(document);
  const loaded = loadWorkbookRuntime(reopened.document, {}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  const runtime = loaded.runtime, before = runtime.snapshot();
  expect(before.format(id, {row: 1, col: 6}).format?.bgColor).toEqual({hex: "#a1b8e1"});
  expect((await runtime.execute({kind: "workbook.setColorTheme", expectedColorTheme: before.colorTheme,
    colorTheme: {colors: {...before.colorTheme.colors, accent1: "#ff00ff", dk1: "#cc0000"}}})).status).toBe("committed");
  const next = runtime.snapshot();
  expect(next.format(id, {row: 1, col: 6}).format?.bgColor).toEqual({hex: "#ff7dff"});
  expect(next.format(id, {row: 1, col: 6}).format?.textColor).toEqual({hex: "#cc0000"});
  expect(next.format(id, {row: 0, col: 5}).format).toMatchObject({bgColor: {hex: "#1f5f7a"}, textColor: {hex: "#ffffff"}});
  expect(next.format(id, {row: 2, col: 5}).format?.bgColor).toEqual({hex: "#e5f2f7"});
  expect(next.document().sheets).toEqual(document.sheets);
  const exported = await adapter.export(next.document()), again = await adapter.import(exported.bytes);
  expect(again.diagnostics.filter(item => /table theme colors/.test(item.message))).toEqual([]);
  expect(again.document.defaultTextColor).toEqual({kind: "theme", slot: "dk1"});
  expect(again.document.sheets[id].cells.find(cell => cell.row === 1 && cell.col === 6)?.data.format?.bgColor).toEqual({kind: "theme", slot: "accent1", tint: 0.499984740745262});
  runtime.dispose();
});
it("accepts omitted default stripe sizes and empty second stripes but rejects changed definitions regardless of name", async () => {
  const {workbook} = await readXlsx(await fixture()), definition = workbook.customTableStyles![0];
  const emptyIndex = workbook.differentialStyles!.length;
  for (const size of [undefined, 1]) {
    const result = await adapter.import(await writeXlsx({...workbook, differentialStyles: [...workbook.differentialStyles!, {}], customTableStyles: [{...definition,
      elements: [...definition.elements.map(item => item.type.endsWith("Stripe") ? {...item, size} : item),
        {type: "secondColumnStripe", differentialStyleIndex: emptyIndex, size}, {type: "secondRowStripe", differentialStyleIndex: emptyIndex, size}]}]}));
    expect(result.diagnostics.filter(item => /table theme colors/.test(item.message))).toEqual([]);
  }
  const altered = [
    {...definition, pivot: true}, {...definition, table: false},
    {...definition, elements: definition.elements.map(item => item.type === "firstRowStripe" ? {...item, size: 2} : item)},
    {...definition, elements: [...definition.elements, {type: "wholeTable", differentialStyleIndex: 5}]},
    {...definition, elements: definition.elements.filter(item => item.type !== "headerRow")},
    {...definition, elements: [...definition.elements, {type: "secondRowStripe", size: 2, differentialStyleIndex: emptyIndex}]},
  ];
  expect(altered).toHaveLength(6);
  for (const style of altered) {
    const result = await adapter.import(await writeXlsx({...workbook, differentialStyles: [...workbook.differentialStyles!, {}], customTableStyles: [style]}));
    expect(result.diagnostics.filter(item => /table theme colors/.test(item.message))).toHaveLength(1);
  }
  await expect(adapter.import(await writeXlsx({...workbook, customTableStyles: [{...definition,
    elements: [...definition.elements, definition.elements[0]]}]}))).rejects.toThrow("Invalid custom table style element.");
  const changedRgb = await adapter.import(await writeXlsx({...workbook, differentialStyles: workbook.differentialStyles!.map((style, i) => i === 5 ? {...style, fillColor: "#123456"} : style)}));
  expect(changedRgb.diagnostics.filter(item => /table theme colors/.test(item.message))).toHaveLength(1);
});
