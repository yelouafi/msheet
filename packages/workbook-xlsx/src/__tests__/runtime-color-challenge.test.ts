import {expect, it} from "vitest";
import {createOoxmlPackage, readOoxmlArchive, writeOoxmlArchive} from "@msheet/ooxml";
import {readXlsx, writeXlsx} from "@msheet/xlsx";
import {RuntimeWorkbookXlsxAdapter} from "../runtime-workbook-xlsx-adapter";

const adapter = new RuntimeWorkbookXlsxAdapter({});
const text = (value: string) => new TextEncoder().encode(value);
const xml = (parts: ReadonlyMap<string, Uint8Array>, path: string) => new TextDecoder().decode(parts.get(path));
async function fixture(name: string) {
  const module = "node:fs/promises", {readFile} = await import(module);
  return new Uint8Array(await readFile(new URL(`../../test-data/color-themes/${name}.xlsx`, import.meta.url)));
}
const tableWarning = {severity: "warning", code: "tables-and-filters", message: "SpreadsheetML table theme colors are approximated with the supported model's table palette.", sheetName: "Sheet1"};

it("imports unused optional-DXF styles and warns only when an unsupported definition is referenced", async () => {
  const parts = new Map((await readOoxmlArchive(await fixture("fixed-table-excel-resaved"))).parts);
  parts.set("xl/styles.xml", text(xml(parts, "xl/styles.xml").replace('<tableStyles count="1"', '<tableStyles count="2"').replace('</tableStyles>', '<tableStyle name="External" pivot="0" table="1" count="1"><tableStyleElement type="firstRowStripe" size="2"/></tableStyle></tableStyles>')));
  const unused = await adapter.import(await writeOoxmlArchive(createOoxmlPackage(parts)));
  expect(Object.values(unused.document.tables)).toHaveLength(1);
  expect(unused.diagnostics.filter(item => /table theme colors/.test(item.message))).toEqual([]);
  parts.set("xl/tables/table1.xml", text(xml(parts, "xl/tables/table1.xml").replace('name="MsheetFixedTable"', 'name="External"')));
  const used = await adapter.import(await writeOoxmlArchive(createOoxmlPackage(parts)));
  expect(Object.values(used.document.tables)).toHaveLength(1);
  expect(used.diagnostics.filter(item => /table theme colors/.test(item.message))).toEqual([tableWarning]);
});

it("recognizes absent DXFs only for empty fixed-table roles and retains meaningful-role and size checks", async () => {
  const {workbook} = await readXlsx(await fixture("fixed-table-excel-resaved")), definition = workbook.customTableStyles![0];
  const empty = {type: "secondRowStripe", size: 1};
  const supported = await adapter.import(await writeXlsx({...workbook, customTableStyles: [{...definition, elements: [...definition.elements, empty]}]}));
  expect(supported.diagnostics.filter(item => /table theme colors/.test(item.message))).toEqual([]);
  const unsupported = [
    {...definition, elements: [...definition.elements, {...empty, size: 2}]},
    {...definition, elements: definition.elements.map(item => item.type === "headerRow" ? {type: item.type} : item)},
  ];
  expect(unsupported).toHaveLength(2);
  for (const style of unsupported) {
    const imported = await adapter.import(await writeXlsx({...workbook, customTableStyles: [style]}));
    expect(imported.diagnostics.filter(item => /table theme colors/.test(item.message))).toEqual([tableWarning]);
  }
});

it("warns when themed CF DXFs flatten and reexports the imported rule as concrete colors", async () => {
  const parts = new Map((await readOoxmlArchive(await fixture("custom-source"))).parts);
  const dxf = '<dxfs count="1"><dxf><font><color theme="1"/></font><fill><patternFill patternType="solid"><fgColor theme="2"/></patternFill></fill></dxf></dxfs>';
  parts.set("xl/styles.xml", text(xml(parts, "xl/styles.xml").replace(/<dxfs\b[^>]*\/>|<dxfs\b[^>]*>[\s\S]*?<\/dxfs>/, "").replace('</styleSheet>', `${dxf}</styleSheet>`)));
  parts.set("xl/worksheets/sheet1.xml", text(xml(parts, "xl/worksheets/sheet1.xml").replace('</worksheet>', '<conditionalFormatting sqref="A3:A4"><cfRule type="cellIs" operator="greaterThan" priority="1" dxfId="0"><formula>0</formula></cfRule></conditionalFormatting></worksheet>')));
  const bytes = await writeOoxmlArchive(createOoxmlPackage(parts)), standalone = await readXlsx(bytes);
  const warning = {code: "conditional-formats", message: "Theme-linked conditional-format colors are imported as concrete RGB colors."};
  expect(standalone.warnings.filter(item => item.code === "conditional-formats")).toEqual([warning]);
  expect(standalone.workbook.differentialStyles).toEqual([{font: {color: "#404040"}, fillColor: "#c0c0c0"}]);
  const imported = await adapter.import(bytes), id = imported.document.sheetOrder[0];
  expect(imported.diagnostics.filter(item => item.code === "conditional-formats")).toEqual([{severity: "warning", ...warning}]);
  expect(imported.document.sheets[id].conditionalFormats).toHaveLength(1);
  expect(imported.document.sheets[id].conditionalFormats![0].format).toEqual({textColor: "#404040", bgColor: "#c0c0c0"});
  const exported = await adapter.export(imported.document), output = await readOoxmlArchive(exported.bytes);
  expect(xml(output.parts, "xl/styles.xml").match(/<dxfs\b[^>]*>([\s\S]*?)<\/dxfs>/)?.[1]).toBe('<dxf><font><color rgb="FF404040"/></font><fill><patternFill patternType="solid"><fgColor rgb="FFC0C0C0"/><bgColor rgb="FFC0C0C0"/></patternFill></fill></dxf>');
  const reopened = await adapter.import(exported.bytes);
  expect(reopened.document.sheets[id].conditionalFormats).toHaveLength(1);
  expect(reopened.document.sheets[id].conditionalFormats![0].format).toEqual({textColor: "#404040", bgColor: "#c0c0c0"});
  expect(reopened.diagnostics.filter(item => item.code === "conditional-formats")).toEqual([]);
});
