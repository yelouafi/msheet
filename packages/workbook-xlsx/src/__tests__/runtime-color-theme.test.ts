import {readSheetFilteredRows} from "@msheet/workbook-runtime";
import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookSnapshot} from "@msheet/workbook-runtime";
import {resolvedColorHex, OFFICE_COLOR_THEME} from "@msheet/core/colors";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {readOoxmlArchive, writeOoxmlArchive, createOoxmlPackage} from "@msheet/ooxml";
import {readXlsx} from "@msheet/xlsx";
import {RuntimeWorkbookXlsxAdapter} from "../runtime-workbook-xlsx-adapter";
const adapter = new RuntimeWorkbookXlsxAdapter({});
const palette = {colors: {lt1: "#f0e1d2", dk1: "#404040", lt2: "#c0c0c0", dk2: "#334455", accent1: "#123456", accent2: "#654321", accent3: "#2468ac", accent4: "#ac6824", accent5: "#13579b", accent6: "#b97531", hlink: "#56789a", folHlink: "#a98765"}};
const slotNames = ["lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"] as const;
const slotHex = ["#f0e1d2", "#404040", "#c0c0c0", "#334455", "#123456", "#654321", "#2468ac", "#ac6824", "#13579b", "#b97531", "#56789a", "#a98765"];
async function fixture(name: string) {
  const fsModule = "node:fs/promises", {readFile} = await import(fsModule);
  return new Uint8Array(await readFile(new URL(`../../test-data/color-themes/${name}.xlsx`, import.meta.url)));
}
const text = (value: string) => new TextEncoder().encode(value);
const xml = (parts: ReadonlyMap<string, Uint8Array>, path: string) => {expect(parts.has(path)).toBe(true); return new TextDecoder().decode(parts.get(path));};
const attributes = (value: string) => Object.fromEntries([...value.matchAll(/(\w+)="([^"]*)"/g)].map(match => [match[1], match[2]]));
/** Inspect physical style references without either color decoder. */
function rawColors(parts: ReadonlyMap<string, Uint8Array>, sheet: number, address: string) {
  const styles = xml(parts, "xl/styles.xml"), cells = xml(parts, `xl/worksheets/sheet${sheet}.xml`);
  const cell = [...cells.matchAll(/<c\b([^>]*)>/g)].map(match => attributes(match[1])).find(item => item.r === address)!;
  expect(cell).toBeDefined();
  const xfs = [...styles.match(/<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/)![1].matchAll(/<xf\b([^>]*)>/g)].map(match => attributes(match[1]));
  const xf = xfs[Number(cell.s ?? 0)];
  const component = (container: string, tag: string, index: string, colorTag: string) => {
    const body = styles.match(new RegExp(`<${container}\\b[^>]*>([\\s\\S]*?)</${container}>`))![1];
    const nodes = [...body.matchAll(new RegExp(`<${tag}(?:\\s[^>]*)?>([\\s\\S]*?)</${tag}>`, "g"))];
    return attributes(nodes[Number(xf[index] ?? 0)][1].match(new RegExp(`<${colorTag}\\b([^>]*)/?>`))?.[1] ?? "");
  };
  return {font: component("fonts", "font", "fontId", "color"), fill: component("fills", "fill", "fillId", "fgColor"), border: component("borders", "border", "borderId", "color")};
}
function assertControls(document: ReturnType<WorkbookSnapshot["document"]>) {
  const loaded = loadWorkbookRuntime(document, {}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  const snapshot = loaded.runtime.snapshot();
  expect(snapshot.sheets).toHaveLength(2);
  for (const sheet of snapshot.sheets) {
    for (const [row, target] of [[2, "textColor"], [4, "bgColor"]] as const) {
      expect([0, 1, 2, 3].map(col => snapshot.cell(sheet.id, {row, col})?.format?.[target])).toEqual([{kind: "theme", slot: "dk1"}, "#404040", {kind: "theme", slot: "dk1", tint: 0.5}, "#9f9f9f"]);
      expect([0, 1, 2, 3].map(col => resolvedColorHex(snapshot.format(sheet.id, {row, col}).format![target]!))).toEqual(["#404040", "#404040", "#9f9f9f", "#9f9f9f"]);
    }
    expect(snapshot.cell(sheet.id, {row: 8, col: 7})?.value).toEqual({kind: "number", value: 30});
  }
  loaded.runtime.dispose();
}
it("preserves an independent complete source palette and all 12 font fill border references through native and XLSX continuation", async () => {
  const imported = await adapter.import(await fixture("custom-source")), document = imported.document;
  expect(document.colorTheme).toEqual(palette);
  expect(document.defaultTextColor).toEqual({kind: "theme", slot: "dk1"});
  expect(document.sheets[document.sheetOrder[0]].cells).toHaveLength(33);
  expect(document.sheets[document.sheetOrder[1]].cells).toHaveLength(21);
  assertControls(document);
  const loaded = loadWorkbookRuntime(document, {}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  for (let index = 0; index < 12; index++) {
    const coord = {row: index + 11, col: 0}, id = document.sheetOrder[0];
    expect(loaded.runtime.snapshot().cell(id, coord)?.format).toMatchObject({textColor: {kind: "theme", slot: slotNames[index]}, bgColor: {kind: "theme", slot: slotNames[index]}});
    expect(loaded.runtime.snapshot().format(id, coord).format?.textColor).toEqual({hex: slotHex[index]});
    expect(loaded.runtime.snapshot().format(id, coord).format?.bgColor).toEqual({hex: slotHex[index]});
    expect(loaded.runtime.snapshot().resolvedBorders(id)[`h:${index + 11}:0`]?.end?.style.color).toEqual({hex: slotHex[index]});
  }
  const native = new RuntimeMsheetFormatAdapter({}), saved = await native.export(document), reopened = await native.import(saved.bytes);
  expect(reopened.document).toEqual(document);
  const exported = await adapter.export(reopened.document);
  expect(exported.diagnostics).toEqual([
    {severity: "warning", code: "dimensions-approximated", message: "Excel column widths and row heights are converted approximately.", sheetName: "Controls"},
    {severity: "warning", code: "dimensions-approximated", message: "Excel column widths and row heights are converted approximately.", sheetName: "Second sheet"},
  ]);
  const parts = (await readOoxmlArchive(exported.bytes)).parts;
  for (const sheet of [1, 2]) for (const [row, role] of [[3, "font"], [5, "fill"], [7, "border"]] as const) {
    expect(["A", "B", "C", "D"].map(col => rawColors(parts, sheet, `${col}${row}`)[role])).toEqual([{theme: "1"}, {rgb: "FF404040"}, {theme: "1", tint: "0.5"}, {rgb: "FF9F9F9F"}]);
  }
  for (let index = 0; index < 12; index++) expect(rawColors(parts, 1, `A${index + 12}`)).toEqual({font: {theme: String(index)}, fill: {theme: String(index)}, border: {theme: String(index)}});
  expect(xml(parts, "xl/_rels/workbook.xml.rels").match(/Type="[^"]*\/theme"/g)).toHaveLength(1);
  expect([...xml(parts, "[Content_Types].xml").matchAll(/<Override\b([^>]*)>/g)].map(match => attributes(match[1])).filter(item => item.PartName === "/xl/theme/theme1.xml")).toEqual([{PartName: "/xl/theme/theme1.xml", ContentType: "application/vnd.openxmlformats-officedocument.theme+xml"}]);
  const decoded = await readXlsx(exported.bytes);
  expect(decoded.workbook.colorTheme).toEqual(palette);
  expect(decoded.workbook.defaultFontColor).toEqual({kind: "theme", slot: "dk1"});
  assertControls((await adapter.import(exported.bytes)).document);
  const changed = {...document, colorTheme: {colors: {...palette.colors, dk1: "#808080"}}};
  const changedExport = await adapter.export(changed), changedParts = (await readOoxmlArchive(changedExport.bytes)).parts;
  expect(xml(changedParts, "xl/styles.xml")).toBe(xml(parts, "xl/styles.xml"));
  expect(xml(changedParts, "xl/theme/theme1.xml")).toContain('<a:dk1><a:srgbClr val="808080"/>');
  expect(xml(parts, "xl/theme/theme1.xml")).toContain('<a:dk1><a:srgbClr val="404040"/>');
  const changedImport = await adapter.import(changedExport.bytes), next = loadWorkbookRuntime(changedImport.document, {}, () => {});
  expect(next.status).toBe("loaded"); if (next.status !== "loaded") throw Error(next.message);
  expect([0, 1, 2, 3].map(col => next.runtime.snapshot().format(document.sheetOrder[0], {row: 2, col}).format?.textColor)).toEqual([{hex: "#808080"}, {hex: "#404040"}, {hex: "#bfbfbf"}, {hex: "#9f9f9f"}]);
  expect([0, 1, 2, 3].map(col => next.runtime.snapshot().format(document.sheetOrder[0], {row: 4, col}).format?.bgColor)).toEqual([{hex: "#808080"}, {hex: "#404040"}, {hex: "#bfbfbf"}, {hex: "#9f9f9f"}]);
  expect([0, 1, 2, 3].map(col => next.runtime.snapshot().resolvedBorders(document.sheetOrder[0])[`h:6:${col}`]?.end?.style.color)).toEqual([{hex: "#808080"}, {hex: "#404040"}, {hex: "#bfbfbf"}, {hex: "#9f9f9f"}]);
  loaded.runtime.dispose(); next.runtime.dispose();
});
it("imports Excel's Automatic font criterion stored as a DXF fill and settles only the explicit RGB row", async () => {
  const bytes = await fixture("font-filter-reference"), parts = (await readOoxmlArchive(bytes)).parts;
  expect(xml(parts, "xl/worksheets/sheet1.xml")).toContain('colorFilter dxfId="0" cellColor="0"');
  expect(xml(parts, "xl/styles.xml")).toContain('<fgColor auto="1"/>');
  const {document} = await adapter.import(bytes), id = document.sheetOrder[0];
  expect(Object.values(document.sheets[id].filters!)).toHaveLength(1);
  expect(Object.values(document.sheets[id].filters!)[0].criteria).toEqual({0: {type: "color", target: "textColor"}});
  expect(readSheetFilteredRows(document, id)).toEqual({3: true});
  const loaded = loadWorkbookRuntime(document, {}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  expect(loaded.runtime.snapshot().sheet(id).filteredRows).toEqual({3: true});
});
it("keeps stale RGB fill visibility manual when no own fill matches the current palette", async () => {
  const {document, diagnostics} = await adapter.import(await fixture("palette-filter-reference")), id = document.sheetOrder[0];
  expect(document.colorTheme?.colors.accent1).toBe("#4472c4");
  expect(Object.values(document.sheets[id].filters!)).toHaveLength(1);
  expect(Object.values(document.sheets[id].filters!)[0].criteria).toEqual({});
  expect(Object.values(document.sheets[id].filters!)[0].hiddenRows).toEqual({});
  expect(document.sheets[id].hiddenRows).toEqual({2: true});
  expect(readSheetFilteredRows(document, id)).toEqual({});
  expect(diagnostics).toEqual([
    {severity: "warning", code: "dimensions-approximated", sheetName: "Sheet1", message: "Excel column widths and row heights are converted approximately."},
    {severity: "warning", code: "named-ranges", message: "Reserved SpreadsheetML defined names are not imported as user names."},
    {severity: "warning", code: "tables-and-filters", sheetName: "Sheet1", message: "Filter on Sheet1!A1:A3 uses criteria msheet cannot represent (column A: colors that match no cell's own format). Rows Excel hid stay hidden, but msheet will not re-evaluate those criteria. Changing or removing this filter unhides them. SUBTOTAL counts manually hidden rows because the sheet is not in filter mode."},
  ]);
});
it.each([undefined, "#404040", {kind: "theme", slot: "dk1", tint: 0.5}] as const)("exports font0 default %j without inventing old native links", async defaultTextColor => {
  const seed = createWorkbookRuntime({}, () => {}), document = {...seed.snapshot().document(), defaultTextColor};
  const exported = await adapter.export(document), decoded = await readXlsx(exported.bytes);
  expect(exported.diagnostics).toEqual([]);
  expect(decoded.workbook.colorTheme).toEqual(OFFICE_COLOR_THEME);
  expect(decoded.workbook.defaultFontColor).toEqual(defaultTextColor ?? "#000000");
  expect(decoded.workbook.styles).toEqual([{}]);
  seed.dispose();
});
it("imports a partial source scheme without padding, resolves usable references and retains unresolved diagnostics", async () => {
  const parts = new Map((await readOoxmlArchive(await fixture("custom-source"))).parts);
  parts.set("xl/theme/theme1.xml", text(xml(parts, "xl/theme/theme1.xml").replace(/<a:dk2>[\s\S]*?<\/a:dk2>/, "")));
  const imported = await adapter.import(await writeOoxmlArchive(createOoxmlPackage(parts)));
  expect(imported.document.colorTheme).toBeUndefined();
  expect(imported.document.defaultTextColor).toBe("#404040");
  const id = imported.document.sheetOrder[0], cells = imported.document.sheets[id].cells;
  expect(cells).toHaveLength(33);
  expect(cells.find(cell => cell.row === 2 && cell.col === 0)?.data.format?.textColor).toBe("#404040");
  expect(cells.find(cell => cell.row === 14 && cell.col === 0)?.data.format?.textColor).toBeUndefined();
  expect(imported.diagnostics.filter(item => item.code === "unsupported-cell-style")).toEqual([
    {severity: "warning", code: "unsupported-cell-style", message: "Theme-linked cell colors are imported as concrete RGB colors."},
    {severity: "warning", code: "unsupported-cell-style", message: "A theme-linked cell color could not be resolved and uses the supported model default."},
  ]);
});

it("fixed table definitions and option flags remain concrete while per-cell theme overrides survive", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 5}, () => {}), id = "sheet-1";
  expect((await runtime.execute({kind: "cells.write", sheetId: id, writes: [{row: 0, col: 0, input: "Name"}, {row: 0, col: 1, input: "Amount"}, {row: 1, col: 0, input: "A"}, {row: 1, col: 1, input: "10"}]})).status).toBe("committed");
  expect((await runtime.execute({kind: "table.create", sheetId: id, start: {row: 0, col: 0}, end: {row: 2, col: 1}})).status).toBe("committed");
  expect((await runtime.execute({kind: "table.setTotalsVisible", tableId: "table-1", visible: true})).status).toBe("committed");
  expect((await runtime.execute({kind: "table.setStyle", tableId: "table-1", options: {bandedRows: false, bandedColumns: true, firstColumn: true, lastColumn: true, showFilterButtons: false}})).status).toBe("committed");
  expect((await runtime.execute({kind: "cells.format", sheetId: id, writes: [{row: 1, col: 0, format: {bgColor: {kind: "theme", slot: "accent1", tint: 0.5}}}]})).status).toBe("committed");
  const exported = await adapter.export(runtime.snapshot().document()), decoded = await readXlsx(exported.bytes), book = decoded.workbook;
  expect(book.customTableStyles).toHaveLength(1);
  const definition = book.customTableStyles![0];
  expect(definition.name).toBe("MsheetFixedTable"); expect(definition.table).toBe(true); expect(definition.pivot).toBe(false);
  expect(definition.elements.map(item => [item.type, item.size, book.differentialStyles![item.differentialStyleIndex!]])).toEqual([
    ["firstColumnStripe", 1, {fillColor: "#f7fbfd"}], ["secondColumnStripe", 1, {}],
    ["firstRowStripe", 1, {fillColor: "#eef7fb"}], ["secondRowStripe", 1, {}],
    ["firstColumn", undefined, {fillColor: "#e5f2f7", font: {bold: true}}], ["lastColumn", undefined, {fillColor: "#e5f2f7", font: {bold: true}}],
    ["headerRow", undefined, {fillColor: "#1f5f7a", font: {bold: true, color: "#ffffff"}}],
    ["firstHeaderCell", undefined, {fillColor: "#1f5f7a", font: {bold: true, color: "#ffffff"}}],
    ["lastHeaderCell", undefined, {fillColor: "#1f5f7a", font: {bold: true, color: "#ffffff"}}],
    ["totalRow", undefined, {fillColor: "#f3f6f8", border: {top: {style: "thin", color: "#4472c4"}}}],
    ["firstTotalCell", undefined, {fillColor: "#f3f6f8", font: {bold: true}}], ["lastTotalCell", undefined, {fillColor: "#f3f6f8"}],
  ]);
  expect(book.sheets[0].tables).toHaveLength(1);
  expect(book.sheets[0].tables![0]).toMatchObject({showTotals: true, showFilterButtons: false, style: {name: "MsheetFixedTable", bandedRows: false, bandedColumns: true, firstColumn: true, lastColumn: true}});
  const imported = await adapter.import(exported.bytes), tables = Object.values(imported.document.tables);
  expect(tables).toHaveLength(1); expect(tables[0].style).toEqual({showHeaderRow: true, showFilterButtons: false, bandedRows: false, bandedColumns: true, firstColumn: true, lastColumn: true});
  expect(imported.document.sheets[id].cells.find(cell => cell.row === 1 && cell.col === 0)?.data.format?.bgColor).toEqual({kind: "theme", slot: "accent1", tint: 0.5});
  expect(imported.diagnostics.filter(item => /table theme colors/.test(item.message))).toEqual([]);
  const parts = (await readOoxmlArchive(exported.bytes)).parts, alternate = await adapter.export({...runtime.snapshot().document(), colorTheme: palette});
  const dxfXml = xml(parts, "xl/styles.xml").match(/<dxfs\b[^>]*>([\s\S]*?)<\/dxfs>/)![1];
  expect(dxfXml.match(/<dxf\b/g)).toHaveLength(8);
  expect(dxfXml).not.toContain("theme=");
  expect(xml((await readOoxmlArchive(alternate.bytes)).parts, "xl/styles.xml")).toBe(xml(parts, "xl/styles.xml"));
  // Definitions with a producer name but changed semantics cannot suppress warnings.
  const {writeXlsx} = await import("@msheet/xlsx");
  for (const customTableStyles of [[{...definition, pivot: true}], [{...definition, elements: definition.elements.slice(1)}]]) {
    const result = await adapter.import(await writeXlsx({...book, customTableStyles}));
    expect(result.diagnostics.filter(item => /table theme colors/.test(item.message))).toHaveLength(1);
  }
  runtime.dispose();
});
