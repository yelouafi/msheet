import {expect, it} from "vitest";
import {createOoxmlPackage, readOoxmlArchive, writeOoxmlArchive} from "@msheet/ooxml";
import {readXlsx, writeXlsx} from "@msheet/xlsx";
import {createWorkbookRuntime, loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {OFFICE_COLOR_THEME} from "@msheet/core/colors";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {RuntimeWorkbookXlsxAdapter} from "../runtime-workbook-xlsx-adapter";

const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
const adapter = new RuntimeWorkbookXlsxAdapter(options);
const text = (value: string) => new TextEncoder().encode(value);
const xml = (parts: ReadonlyMap<string, Uint8Array>, path: string) => new TextDecoder().decode(parts.get(path));
const palette = {colors: {...OFFICE_COLOR_THEME.colors, dk1: "#cc0000"}};
const materialized = "Inherited workbook text colors on separate ordinary fonts were exported as explicit copies of the same raw color specification; later default-spec changes will not reach them.";
const automatic = "Excel automatic colors on separate fonts were imported as explicit black because the workbook has a text default; later default changes and computed HYPERLINK blue will not reach them.";
const linkWarning = "Colorless hyperlink fonts retain the supported hyperlink presentation; Excel named hyperlink styles are not preserved.";

it.each(["#cc0000", {kind: "theme", slot: "dk1"}, {kind: "theme", slot: "dk1", tint: 0.5}] as const)("exports partial ordinary fonts with raw default %j and preserves explicit twins and the source document", async defaultTextColor => {
  const seed = createWorkbookRuntime({}, () => {}), source = {...seed.snapshot().document(), colorTheme: palette, defaultTextColor};
  seed.dispose();
  const loaded = loadWorkbookRuntime(source, {}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  const runtime = loaded.runtime, id = "sheet-1";
  expect((await runtime.execute({kind: "cells.write", sheetId: id, writes: Array.from({length: 10}, (_, col) => ({row: 25, col, input: "Control"}))})).status).toBe("committed");
  expect((await runtime.execute({kind: "cells.format", sheetId: id, writes: [
    {row: 25, col: 1, format: {bold: true}}, {row: 25, col: 2, format: {italic: true}},
    {row: 25, col: 3, format: {bold: true, textColor: {kind: "theme", slot: "dk1"}}},
    {row: 25, col: 4, format: {bold: true, textColor: "#cc0000"}},
    {row: 25, col: 5, format: {fontSize: 18}},
    {row: 25, col: 6, format: {bold: true, textColor: {kind: "theme", slot: "accent1", tint: -0.5}}},
    {row: 25, col: 7, format: {underline: true}},
    {row: 25, col: 8, format: {strikethrough: true}},
    {row: 25, col: 9, format: {fontFamily: "Georgia"}},
  ]})).status).toBe("committed");
  const before = runtime.snapshot(), document = before.document(), exported = await adapter.export(document);
  expect(exported.diagnostics).toEqual([{severity: "warning", code: "unsupported-cell-style", message: materialized}]);
  const decoded = await readXlsx(exported.bytes), sheet = decoded.workbook.sheets[0];
  expect(sheet.cells).toHaveLength(10);
  expect(sheet.cells.map(cell => decoded.workbook.styles[cell.styleIndex ?? 0].font?.color)).toEqual([undefined, defaultTextColor, defaultTextColor, {kind: "theme", slot: "dk1"}, "#cc0000", defaultTextColor, {kind: "theme", slot: "accent1", tint: -0.5}, defaultTextColor, defaultTextColor, defaultTextColor]);
  expect(decoded.workbook.defaultFontColor).toEqual(defaultTextColor);
  expect(sheet.cells.slice(7).map(cell => decoded.workbook.styles[cell.styleIndex ?? 0].font)).toEqual([
    {underline: true, color: defaultTextColor}, {strikethrough: true, color: defaultTextColor}, {family: "Georgia", color: defaultTextColor},
  ]);
  const styles = xml((await readOoxmlArchive(exported.bytes)).parts, "xl/styles.xml");
  expect(styles).toContain(typeof defaultTextColor === "string" ? '<color rgb="FFCC0000"/>' : ('tint' in defaultTextColor ? '<color theme="1" tint="0.5"/>' : '<color theme="1"/>'));
  expect(runtime.snapshot()).toBe(before);
  expect(document.sheets[id].cells).toHaveLength(10);
  expect(document.sheets[id].cells.map(cell => cell.data.format?.textColor)).toEqual([undefined, undefined, undefined, {kind: "theme", slot: "dk1"}, "#cc0000", undefined, {kind: "theme", slot: "accent1", tint: -0.5}, undefined, undefined, undefined]);
  expect(document.sheets[id].cells.slice(7).map(cell => cell.data.format)).toEqual([
    {underline: true}, {strikethrough: true}, {fontFamily: "Georgia"},
  ]);
  const native = new RuntimeMsheetFormatAdapter({}), saved = await native.export(document);
  expect((await native.import(saved.bytes)).document).toEqual(document);
  const reopened = await adapter.import(exported.bytes), again = await adapter.export(reopened.document);
  expect(xml((await readOoxmlArchive(again.bytes)).parts, "xl/styles.xml")).toBe(styles);
  expect(again.diagnostics).toEqual([]);
  const continued = loadWorkbookRuntime(reopened.document, {}, () => {});
  expect(continued.status).toBe("loaded"); if (continued.status !== "loaded") throw Error(continued.message);
  const nextRuntime = continued.runtime, beforeTheme = nextRuntime.snapshot();
  expect((await nextRuntime.execute({kind: "workbook.setColorTheme", expectedColorTheme: beforeTheme.colorTheme,
    colorTheme: {colors: {...beforeTheme.colorTheme.colors, dk1: "#404040"}}})).status).toBe("committed");
  const next = nextRuntime.snapshot();
  const expectedDefault = typeof defaultTextColor === "string" ? "#cc0000" : "tint" in defaultTextColor ? "#9f9f9f" : "#404040";
  expect([0, 1, 2, 5, 7, 8, 9].map(col => next.format(id, {row: 25, col}).format?.textColor)).toEqual([
    {hex: expectedDefault}, {hex: expectedDefault}, {hex: expectedDefault}, {hex: expectedDefault}, {hex: expectedDefault}, {hex: expectedDefault}, {hex: expectedDefault},
  ]);
  expect([3, 4].map(col => next.format(id, {row: 25, col}).format?.textColor)).toEqual([{hex: "#404040"}, {hex: "#cc0000"}]);
  expect([7, 8, 9].map(col => next.cell(id, {row: 25, col})?.format?.textColor)).toEqual([defaultTextColor, defaultTextColor, defaultTextColor]);
  const continuedExport = await adapter.export(next.document()), continuedImport = await adapter.import(continuedExport.bytes);
  expect(continuedImport.document.sheets[id].cells.slice(7).map(cell => cell.data.format?.textColor)).toEqual([defaultTextColor, defaultTextColor, defaultTextColor]);
  nextRuntime.dispose();
  runtime.dispose();
});

async function separateFonts(defaultPresent: boolean) {
  const bytes = await writeXlsx({dateSystem: "1900", calculationMode: "automatic", fullCalculationOnLoad: true, colorTheme: palette,
    styles: [{}], sheets: [{name: "Fonts", visibility: "visible", showGridlines: true, frozenRows: 0, frozenColumns: 0, columns: [], rows: [], merges: [],
      cells: Array.from({length: 10}, (_, col) => ({row: 0, col, styleIndex: 0, ...(col === 7 ? {formula: {kind: "ordinary" as const, expression: 'HYPERLINK("https://example.test/formula","Formula")'}} : {value: {kind: "string" as const, value: "Control"}})})),
      hyperlinks: [{range: {start: {row: 0, col: 6}, end: {row: 0, col: 6}}, externalTarget: "https://example.test/manual"}]}]});
  const parts = new Map((await readOoxmlArchive(bytes)).parts);
  parts.set("xl/styles.xml", text(`<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="7"><font>${defaultPresent ? '<color theme="1"/>' : ''}</font><font><b/></font><font><i/><color auto="1"/></font><font><b/><color theme="1"/></font><font><b/><color rgb="FFCC0000"/></font><font><b/><color theme="1" tint="0.5"/></font><font/></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf fontId="0"/></cellStyleXfs><cellXfs count="8"><xf fontId="0"/><xf fontId="1"/><xf fontId="2"/><xf fontId="3"/><xf fontId="4"/><xf fontId="5"/><xf fontId="6"/><xf fontId="1" applyFont="0"/></cellXfs></styleSheet>`));
  const indexes = [0, 1, 2, 3, 4, 5, 1, 1, 6, 7];
  parts.set("xl/worksheets/sheet1.xml", text(xml(parts, "xl/worksheets/sheet1.xml").replace(/<c\b([^>]*)>/g, (_match, attrs: string) => {
    const col = attrs.match(/r="([A-J])1"/)![1].charCodeAt(0) - 65;
    return `<c${attrs.replace(/ s="\d+"/, '')} s="${indexes[col]}">`;
  })));
  return writeOoxmlArchive(createOoxmlPackage(parts));
}

it.each([true, false])("imports separate absent/automatic fonts structurally with default present=%s and preserves link behavior", async defaultPresent => {
  const bytes = await separateFonts(defaultPresent), raw = await readXlsx(bytes);
  expect(raw.automaticFontStyleIndexes).toEqual([1, 2, 6]);
  expect(raw.workbook.styles).toHaveLength(8);
  expect(raw.workbook.styles[1]).toEqual({font: {bold: true}});
  expect(raw.workbook.styles[2]).toEqual({font: {italic: true}});
  const imported = await adapter.import(bytes), {document} = imported, id = document.sheetOrder[0];
  expect(document.sheets[id].cells).toHaveLength(10);
  expect(document.sheets[id].cells.map(cell => cell.data.format?.textColor)).toEqual([undefined, defaultPresent ? "#000000" : undefined, defaultPresent ? "#000000" : undefined, {kind: "theme", slot: "dk1"}, "#cc0000", {kind: "theme", slot: "dk1", tint: 0.5}, undefined, defaultPresent ? "#000000" : undefined, defaultPresent ? "#000000" : undefined, undefined]);
  expect(imported.diagnostics.filter(item => item.message === automatic)).toEqual(defaultPresent ? [{severity: "warning", code: "unsupported-cell-style", message: automatic}] : []);
  expect(imported.diagnostics.filter(item => item.message === linkWarning)).toEqual([{severity: "warning", code: "hyperlinks", message: linkWarning}]);
  const loaded = loadWorkbookRuntime(document, options, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  const runtime = loaded.runtime, before = runtime.snapshot();
  expect(before.format(id, {row: 0, col: 6}).format?.textColor).toEqual(defaultPresent ? {hex: "#0563c1"} : undefined);
  expect(before.cell(id, {row: 0, col: 7})).toMatchObject({value: "Formula", formulaHyperlinkTarget: "https://example.test/formula"});
  expect(before.format(id, {row: 0, col: 7}).format?.textColor).toEqual(defaultPresent ? {hex: "#000000"} : undefined);
  expect((await runtime.execute({kind: "workbook.setColorTheme", expectedColorTheme: before.colorTheme, colorTheme: {colors: {...before.colorTheme.colors, dk1: "#00cc00"}}})).status).toBe("committed");
  const next = runtime.snapshot();
  expect([0, 1, 3, 4, 9].map(col => next.format(id, {row: 0, col}).format?.textColor)).toEqual([defaultPresent ? {hex: "#00cc00"} : undefined, defaultPresent ? {hex: "#000000"} : undefined, {hex: "#00cc00"}, {hex: "#cc0000"}, defaultPresent ? {hex: "#00cc00"} : undefined]);
  const exported = await adapter.export(document), decoded = await readXlsx(exported.bytes);
  const manual = decoded.workbook.sheets[0].cells.find(cell => cell.col === 6)!;
  expect(decoded.workbook.styles[manual.styleIndex ?? 0].font?.color).toBeUndefined();
  expect(exported.diagnostics.filter(item => item.code === "hyperlinks")).toEqual([{severity: "warning", code: "hyperlinks", message: linkWarning}]);
  runtime.dispose();
});
