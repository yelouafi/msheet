import {expect, it} from "vitest";
import {createOoxmlPackage} from "@msheet/ooxml";
import {decodeXlsxCoreWorkbook, encodeXlsxCoreWorkbook, type XlsxCoreWorkbookRecord, readXlsx, writeXlsx} from "../index";
import {decodeXstring, encodeXstring, readXstringAttribute, readXstringText, writeXstringXml, xstringUnsupportedFields} from "../spreadsheetml-xstring";
import {tokenizeXml} from "@msheet/ooxml";

it.each([
  ["_x000D_", "\r"], ["_x0000__x0001__x001F_", "\u0000\u0001\u001f"],
  ["_x00af__x00AF_", "¯¯"], ["_x005F_x0041_", "_x0041_"],
  ["_xD83D__xde00_", "😀"], ["_xD800_a_xDC00_", "\ud800a\udc00"],
  ["_xFFFE__xffff_", "\ufffe\uffff"], ["plain_under_score", "plain_under_score"],
  ["_x00G1_ _x000D _x12345_ _X0041_", "_x00G1_ _x000D _x12345_ _X0041_"],
  ["_x005F__x0041_", "_A"],
])("decodes %j in a single pass", (encoded, decoded) => {
  expect(decodeXstring(encoded)).toBe(decoded);
});

it.each([
  ["\u0000\u0001\u0002\u0003\u0004\u0005\u0006\u0007\b\t\n\u000b\f\r\u000e\u000f", "_x0000__x0001__x0002__x0003__x0004__x0005__x0006__x0007__x0008_\t\n_x000B__x000C__x000D__x000E__x000F_"],
  ["\u0010\u0011\u0012\u0013\u0014\u0015\u0016\u0017\u0018\u0019\u001a\u001b\u001c\u001d\u001e\u001f", "_x0010__x0011__x0012__x0013__x0014__x0015__x0016__x0017__x0018__x0019__x001A__x001B__x001C__x001D__x001E__x001F_"],
  ["\ufffe\uffff", "_xFFFE__xFFFF_"], ["\ud800a\udc00", "_xD800_a_xDC00_"],
  ["😀𐀀", "😀𐀀"], ["_x0041_ _x00af_ _x005F_", "_x005F_x0041_ _x005F_x00af_ _x005F_x005F_"],
  ["plain_under_score _x00G1_ _x000D _X0041_", "plain_under_score _x00G1_ _x000D _X0041_"],
])("encodes %j without changing safe characters", (decoded, encoded) => {
  expect(encodeXstring(decoded)).toBe(encoded);
  expect(decodeXstring(encoded)).toBe(decoded);
});

function workbook(cells: XlsxCoreWorkbookRecord["sheets"][number]["cells"] = []): XlsxCoreWorkbookRecord {
  return {dateSystem: "1900", calculationMode: "automatic", fullCalculationOnLoad: true, styles: [{}],
    sheets: [{name: "Strings", visibility: "visible", showGridlines: true, frozenRows: 0, frozenColumns: 0,
      rows: [], columns: [], merges: [], cells}]};
}

it("preserves CR, controls and literal escapes in cell strings and formulas", () => {
  const source = workbook([
    {row: 0, col: 0, value: {kind: "string", value: "a\rb\u0001_x0041_"}},
    {row: 1, col: 0, stringStorage: "inline", value: {kind: "string", value: "a\rb\u0001_x0041_"}},
    {row: 2, col: 0, formula: {kind: "ordinary", expression: '"a\rb\u0001_x0041_"'}, value: {kind: "string", value: "a\rb\u0001_x0041_"}},
  ]);
  const first = encodeXlsxCoreWorkbook(source);
  const decoded = decodeXlsxCoreWorkbook(first);
  expect(decoded.workbook.sheets).toHaveLength(1);
  expect(decoded.workbook.sheets[0]!.cells).toEqual([
    {row: 0, col: 0, value: {kind: "string", value: "a\rb\u0001_x0041_"}},
    {row: 1, col: 0, value: {kind: "string", value: "a\rb\u0001_x0041_"}},
    {row: 2, col: 0, formula: {kind: "ordinary", expression: '"a\rb\u0001_x0041_"'}, value: {kind: "string", value: "a\rb\u0001_x0041_"}},
  ]);
  expect(decoded.warnings).toEqual([]);
  const second = encodeXlsxCoreWorkbook(decoded.workbook);
  expect(encodeXlsxCoreWorkbook(decodeXlsxCoreWorkbook(second).workbook).parts).toEqual(second.parts);
});

it("applies name length limits to decoded names rather than their longer escape spellings", () => {
  const base = workbook();
  const decoded = decodeXlsxCoreWorkbook(encodeXlsxCoreWorkbook({...base,
    definedNames: [{name: "N" + "_x0041_".repeat(36), expression: "1"}],
    sheets: [{...base.sheets[0]!, tables: [{id: 1, name: "T" + "_x0041_".repeat(36), hasHeaders: true, showTotals: false, showFilterButtons: false,
      range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, columns: [{id: 1, name: "Column"}],
      style: {firstColumn: false, lastColumn: false, bandedRows: false, bandedColumns: false}}]}],
  }));
  expect(decoded.workbook.definedNames).toHaveLength(1);
  expect(decoded.workbook.definedNames?.[0]?.name).toMatch(/^N(?:_x0041_){36}$/);
  expect(decoded.workbook.sheets).toHaveLength(1);
  expect(decoded.workbook.sheets[0]?.tables).toHaveLength(1);
  expect(decoded.workbook.sheets[0]?.tables?.[0]?.name).toMatch(/^T(?:_x0041_){36}$/);
  expect(decoded.warnings).toEqual([]);
});

it("encodes name controls before XML serialization without trimming the name's characters", () => {
  const base = workbook();
  const decoded = decodeXlsxCoreWorkbook(encodeXlsxCoreWorkbook({...base,
    definedNames: [{name: "\tN\r\u0001_x0041_", expression: "1"}],
    sheets: [{...base.sheets[0]!, tables: [{id: 1, name: "\nT\r\u0001_x0041_", hasHeaders: true, showTotals: false, showFilterButtons: false,
      range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, columns: [{id: 1, name: "\rC\u0001_x0041_"}],
      style: {firstColumn: false, lastColumn: false, bandedRows: false, bandedColumns: false}}]}],
  }));
  expect(decoded.workbook.definedNames).toEqual([{name: "\tN\r\u0001_x0041_", expression: "1"}]);
  expect(decoded.workbook.sheets).toHaveLength(1);
  expect(decoded.workbook.sheets[0]?.tables).toHaveLength(1);
  expect(decoded.workbook.sheets[0]?.tables?.[0]?.name).toBe("\nT\r\u0001_x0041_");
  expect(decoded.workbook.sheets[0]?.tables?.[0]?.columns).toEqual([{id: 1, name: "\rC\u0001_x0041_"}]);
  expect(decoded.warnings).toEqual([]);
});

it("decodes joined text per t element, including CDATA and entities, without crossing runs", () => {
  const parts = new Map(encodeXlsxCoreWorkbook(workbook()).parts);
  parts.set("xl/sharedStrings.xml", new TextEncoder().encode('<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>_x00<![CDATA[0]]>&#68;_</t></si><si><r><t>_x00</t></r><r><t>41_</t></r></si><si><r><t>_x005F_x0041_</t></r><r><t>_x0042_</t></r></si></sst>'));
  // Reuse the writer's relationship assignment for a shared-string workbook.
  const source = workbook([0, 1, 2].map(row => ({row, col: 0, value: {kind: "string" as const, value: String(row)}})));
  const populated = new Map(encodeXlsxCoreWorkbook(source).parts);
  populated.set("xl/sharedStrings.xml", parts.get("xl/sharedStrings.xml")!);
  const decoded = decodeXlsxCoreWorkbook(createOoxmlPackage(populated));
  expect(decoded.workbook.sheets).toHaveLength(1);
  expect(decoded.workbook.sheets[0]!.cells).toEqual([
    {row: 0, col: 0, value: {kind: "string", value: "\r"}},
    {row: 1, col: 0, value: {kind: "string", value: "_x0041_", richText: true}},
    {row: 2, col: 0, value: {kind: "string", value: "_x0041_B", richText: true}},
  ]);
  expect(decoded.warnings).toEqual([{code: "rich-text", message: "Rich text is imported as plain text.", sheetName: "Strings"}]);
});

it("joins inline and legacy-comment tokens before decoding each run", () => {
  const base = workbook();
  const parts = new Map(encodeXlsxCoreWorkbook({...base, sheets: [{...base.sheets[0]!,
    cells: [{row: 0, col: 0, stringStorage: "inline", value: {kind: "string", value: "placeholder"}}],
    notes: [{row: 0, col: 0, author: "Author", text: "placeholder"}],
  }]}).parts);
  const runs = '<r><t>_x00<![CDATA[0]]>&#68;_</t></r><r><t>_x00</t></r><r><t>41_</t></r><r><t>_x005F_x0041_</t></r><r><t>_x0042_</t></r>';
  const sheet = new TextDecoder().decode(parts.get("xl/worksheets/sheet1.xml"));
  parts.set("xl/worksheets/sheet1.xml", new TextEncoder().encode(sheet.replace(/<is>.*?<\/is>/, `<is>${runs}</is>`)));
  const comments = new TextDecoder().decode(parts.get("xl/comments1.xml"));
  expect(comments).toContain("placeholder");
  parts.set("xl/comments1.xml", new TextEncoder().encode(comments.replace(/<text>.*?<\/text>/, `<text>${runs}</text>`).replace('<author>Author</author>', '<author>_x00<![CDATA[0]]>&#68;_Name</author>')));
  const decoded = decodeXlsxCoreWorkbook(createOoxmlPackage(parts));
  expect(decoded.workbook.sheets).toHaveLength(1);
  expect(decoded.workbook.sheets[0]?.cells).toEqual([{row: 0, col: 0, value: {kind: "string", value: "\r_x0041__x0041_B", richText: true}}]);
  expect(decoded.workbook.sheets[0]?.notes).toEqual([{row: 0, col: 0, author: "\rName", text: "\r_x0041__x0041_B"}]);
  expect(decoded.warnings).toEqual([
    {code: "rich-text", message: "Rich text is imported as plain text.", sheetName: "Strings"},
    {code: "notes", message: "Richly formatted note text was imported as plain text.", sheetName: "Strings"},
  ]);
});

it("round-trips supported ST_Xstring fields with CR, controls and literal escapes with stable second-export bytes", async () => {
  const base = workbook();
  const source: XlsxCoreWorkbookRecord = {...base,
    styles: [{}, {numberFormat: '"a\rb\u0001_x0041_z"0', font: {family: "a\rb\u0001_x0041_z"}}],
    definedNames: [{name: "Namea\rb\u0001_x0041_z", expression: '"a\rb\u0001_x0041_z"', comment: "a\rb\u0001_x0041_z"}],
    pivotCaches: [{cacheId: 1, source: {kind: "range", sheetIndex: 0, range: {start: {row: 0, col: 0}, end: {row: 1, col: 1}}},
      refreshOnLoad: false, fields: [{name: "a\rb\u0001_x0041_z", sharedItems: [{value: {kind: "string", value: "a\rb\u0001_x0041_z"}}]},
        {name: "Amount", sharedItems: []}], records: [[{kind: "string", value: "a\rb\u0001_x0041_z"}, {kind: "number", value: 10}]]}],
    sheets: [{...base.sheets[0]!, name: "Strings",
      cells: [{row: 0, col: 0, value: {kind: "string", value: "a\rb\u0001_x0041_z"}},
        {row: 0, col: 1, value: {kind: "string", value: "Amount"}},
        {row: 1, col: 0, value: {kind: "string", value: "a\rb\u0001_x0041_z"}},
        {row: 1, col: 1, value: {kind: "number", value: 10}, styleIndex: 1}],
      notes: [{row: 0, col: 0, author: "a\rb\u0001_x0041_z", text: "a\rb\u0001_x0041_z"}],
      hyperlinks: [{range: {start: {row: 0, col: 0}, end: {row: 0, col: 0}}, externalTarget: "https://example.com/",
        location: "a\rb\u0001_x0041_z", tooltip: "a\rb\u0001_x0041_z", display: "a\rb\u0001_x0041_z"}],
      dataValidations: [{dialect: "standard", ranges: [{start: {row: 1, col: 0}, end: {row: 1, col: 0}}], type: "decimal", operator: "between",
        formula1: '"a\rb\u0001_x0041_z"', formula2: '"a\rb\u0001_x0041_z"', allowBlank: true, showDropDown: false,
        showInputMessage: true, showErrorMessage: true, errorStyle: "stop", promptTitle: "a\rb\u0001_x0041_z", prompt: "a\rb\u0001_x0041_z", errorTitle: "a\rb\u0001_x0041_z", error: "a\rb\u0001_x0041_z"}],
      autoFilter: {range: {start: {row: 0, col: 0}, end: {row: 1, col: 1}}, columns: [
        {col: 0, criterion: {kind: "values", values: ["a\rb\u0001_x0041_z"], includeBlank: false}},
        {col: 1, criterion: {kind: "custom", join: "and", criteria: [{operator: "equal", value: "a\rb\u0001_x0041_z"}]}}]},
      tables: [{id: 1, name: "Tablea\rb\u0001_x0041_z", range: {start: {row: 4, col: 0}, end: {row: 6, col: 0}}, hasHeaders: true, showTotals: true, showFilterButtons: false,
        columns: [{id: 1, name: "a\rb\u0001_x0041_z", calculatedFormula: '"a\rb\u0001_x0041_z"', totalFunction: "custom", totalFormula: '"a\rb\u0001_x0041_z"'}],
        style: {name: "a\rb\u0001_x0041_z", firstColumn: false, lastColumn: false, bandedRows: false, bandedColumns: false}}],
      pivotTables: [{name: "a\rb\u0001_x0041_z", cacheId: 1, fieldCount: 2, dataFieldCount: 1, location: {start: {row: 10, col: 0}, end: {row: 12, col: 1}},
        rowFieldIndexes: [0], columnFieldIndexes: [], reportFieldIndexes: [], filters: [{kind: "label", fieldIndex: 0, operator: "equals", value: "a\rb\u0001_x0041_z"}],
        dataFields: [{fieldIndex: 1, name: "a\rb\u0001_x0041_z", aggregation: "sum"}], grandTotalMode: "off", subtotalFieldIndexes: [], reportLayout: "tabular",
        showItemsWithNoDataFieldIndexes: [], sort: [], style: {styleId: "none", showRowHeaders: true, showColumnHeaders: true, bandedRows: false, bandedColumns: false}}],
      printSettings: {orientation: "portrait", paperSize: {kind: "preset", id: "a4"}, margins: {kind: "preset", id: "normal"}, scaling: {kind: "actual"}, printGridlines: false, printHeadings: false,
        headerFooter: {header: {center: {kind: "text", text: "a\rb\u0001_x0041_z"}}, footer: {left: {kind: "text", text: "a\rb\u0001_x0041_z"}}}},
      conditionalFormats: [{ranges: [{start: {row: 1, col: 0}, end: {row: 1, col: 0}}], priority: 1, stopIfTrue: false, condition: {type: "formula", expression: 'A1="a\rb\u0001_x0041_z"'}, differentialStyleIndex: 0}],
      protection: {permissions: {selectLockedCells: true, selectUnlockedCells: true, formatCells: false, formatColumns: false, formatRows: false, insertColumns: false, insertRows: false, insertHyperlinks: false, deleteColumns: false, deleteRows: false, sort: false, autoFilter: false, pivotTables: false, editObjects: false, editScenarios: false},
        verifier: {kind: "modern", algorithm: "a\rb\u0001_x0041_z", hashValue: "AQ==", saltValue: "Ag==", spinCount: 1},
        editableRanges: [{name: "a\rb\u0001_x0041_z", ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}], access: {kind: "password", verifier: {kind: "modern", algorithm: "a\rb\u0001_x0041_z", hashValue: "AQ==", saltValue: "Ag==", spinCount: 1}}}]},
      charts: [{name: "Chart", type: "column", zIndex: 1, pivotSource: {sheetIndex: 0, pivotTableName: "a\rb\u0001_x0041_z", formatId: 0}, anchor: {row: 15, col: 0, offsetX: 0, offsetY: 0, width: 400, height: 300},
        series: [{name: "a\rb\u0001_x0041_z", valuesSource: {sheetIndex: 0, range: {start: {row: 1, col: 1}, end: {row: 1, col: 1}}}, categorySource: {sheetIndex: 0, range: {start: {row: 1, col: 0}, end: {row: 1, col: 0}}}}],
        showTitle: false, showLegend: false, showCategoryAxis: true, showValueAxis: true, showGridlines: true,
        axes: {primaryValue: {numberFormat: '"a\rb\u0001_x0041_z"0'}}}],
    }, {...base.sheets[0]!, name: "a\rb\u0001_x0041_z"}], differentialStyles: [{font: {bold: true}}],
  };
  const first = encodeXlsxCoreWorkbook(source);
  const decoded = decodeXlsxCoreWorkbook(first);
  const sheet = decoded.workbook.sheets[0]!;
  expect(decoded.workbook.sheets).toHaveLength(2);
  expect(decoded.workbook.sheets[1]?.name).toBe("a\rb\u0001_x0041_z");
  expect(sheet.cells).toHaveLength(4);
  expect(sheet.cells[2]!.value).toEqual({kind: "string", value: "a\rb\u0001_x0041_z"});
  expect(decoded.workbook.styles).toHaveLength(2);
  expect(decoded.workbook.styles[1]).toMatchObject({numberFormat: '"a\rb\u0001_x0041_z"0', font: {family: "a\rb\u0001_x0041_z"}});
  expect(decoded.workbook.definedNames).toEqual([{name: "Namea\rb\u0001_x0041_z", expression: '"a\rb\u0001_x0041_z"', comment: "a\rb\u0001_x0041_z"}]);
  expect(sheet.notes).toEqual([{row: 0, col: 0, author: "a\rb\u0001_x0041_z", text: "a\rb\u0001_x0041_z"}]);
  expect(sheet.hyperlinks).toEqual([{range: {start: {row: 0, col: 0}, end: {row: 0, col: 0}}, externalTarget: "https://example.com/", location: "a\rb\u0001_x0041_z", tooltip: "a\rb\u0001_x0041_z", display: "a\rb\u0001_x0041_z"}]);
  expect(sheet.dataValidations).toHaveLength(1);
  expect(sheet.dataValidations?.[0]).toMatchObject({formula1: '"a\rb\u0001_x0041_z"', formula2: '"a\rb\u0001_x0041_z"', promptTitle: "a\rb\u0001_x0041_z", prompt: "a\rb\u0001_x0041_z", errorTitle: "a\rb\u0001_x0041_z", error: "a\rb\u0001_x0041_z"});
  expect(sheet.autoFilter?.columns).toEqual([{col: 0, criterion: {kind: "values", values: ["a\rb\u0001_x0041_z"], includeBlank: false}}, {col: 1, criterion: {kind: "custom", join: "and", criteria: [{operator: "equal", value: "a\rb\u0001_x0041_z"}]}}]);
  expect(sheet.tables).toHaveLength(1);
  expect(sheet.tables?.[0]).toMatchObject({name: "Tablea\rb\u0001_x0041_z", columns: [{id: 1, name: "a\rb\u0001_x0041_z", calculatedFormula: '"a\rb\u0001_x0041_z"', totalFunction: "custom", totalFormula: '"a\rb\u0001_x0041_z"'}], style: {name: "a\rb\u0001_x0041_z"}});
  expect(decoded.workbook.pivotCaches).toHaveLength(1);
  expect(decoded.workbook.pivotCaches?.[0]?.fields).toEqual([{name: "a\rb\u0001_x0041_z", sharedItems: [{value: {kind: "string", value: "a\rb\u0001_x0041_z"}}]}, {name: "Amount", sharedItems: []}]);
  expect(decoded.workbook.pivotCaches?.[0]?.records).toEqual([[{kind: "string", value: "a\rb\u0001_x0041_z"}, {kind: "number", value: 10}]]);
  expect(sheet.pivotTables).toHaveLength(1);
  expect(sheet.pivotTables?.[0]).toMatchObject({name: "a\rb\u0001_x0041_z", dataFields: [{fieldIndex: 1, name: "a\rb\u0001_x0041_z", aggregation: "sum"}], filters: [{kind: "label", fieldIndex: 0, operator: "equals", value: "a\rb\u0001_x0041_z"}]});
  expect(sheet.printSettings?.headerFooter).toEqual({header: {center: {kind: "text", text: "a\rb\u0001_x0041_z"}}, footer: {left: {kind: "text", text: "a\rb\u0001_x0041_z"}}});
  expect(sheet.conditionalFormats).toHaveLength(1);
  expect(sheet.conditionalFormats?.[0]?.condition).toEqual({type: "formula", expression: 'A1="a\rb\u0001_x0041_z"'});
  expect(sheet.charts).toHaveLength(1);
  expect(sheet.charts?.[0]?.series).toHaveLength(1);
  expect(sheet.charts?.[0]?.series[0]?.name).toBe("a\rb\u0001_x0041_z");
  expect(sheet.charts?.[0]?.axes?.primaryValue?.numberFormat).toBe('"a\rb\u0001_x0041_z"0');
  expect(sheet.charts?.[0]?.pivotSource).toEqual({sheetIndex: 0, pivotTableName: "a\rb\u0001_x0041_z", formatId: 0});
  expect(sheet.protection?.verifier).toEqual({kind: "modern", algorithm: "a\rb\u0001_x0041_z", hashValue: "AQ==", saltValue: "Ag==", spinCount: 1});
  expect(sheet.protection?.editableRanges).toEqual([{name: "a\rb\u0001_x0041_z", ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}], access: {kind: "password", verifier: {kind: "modern", algorithm: "a\rb\u0001_x0041_z", hashValue: "AQ==", saltValue: "Ag==", spinCount: 1}}}]);
  const firstBytes = await writeXlsx(decoded.workbook);
  expect(await writeXlsx((await readXlsx(firstBytes)).workbook)).toEqual(firstBytes);
  const second = encodeXlsxCoreWorkbook(decoded.workbook);
  expect(encodeXlsxCoreWorkbook(decodeXlsxCoreWorkbook(second).workbook).parts).toEqual(second.parts);
});

it("leaves VML ids, DrawingML and threaded-comment text literal and replaces forbidden non-Xstring characters per field kind", () => {
  const root = {type: "element" as const, name: {localName: "root"}, children: [
    {type: "element" as const, name: {localName: "shape", namespaceUri: "urn:schemas-microsoft-com:vml"}, attributes: [{name: {localName: "id"}, value: "_x0000_s1025"}]},
    {type: "element" as const, name: {localName: "t", namespaceUri: "http://schemas.openxmlformats.org/drawingml/2006/main"}, children: [{type: "text" as const, value: "_x0041_\u0001\uffff\ud800😀"}]},
    {type: "element" as const, name: {localName: "t", namespaceUri: "http://schemas.openxmlformats.org/drawingml/2006/main"}, children: [{type: "text" as const, value: "\u0002"}]},
    {type: "element" as const, name: {localName: "text", namespaceUri: "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"}, children: [{type: "text" as const, value: "_x0041_\u0001"}]},
  ]};
  const bytes = writeXstringXml(root);
  expect(xstringUnsupportedFields(bytes)).toEqual(["a:t#text", "threadedComment:text#text"]);
  const text: string[] = [], ids: string[] = [];
  let name: {localName: string; namespaceUri: string | null} | undefined;
  for (const token of tokenizeXml(bytes)) {
    if (token.type === "start-element") {
      name = token.name;
      const id = readXstringAttribute(token, "id");
      if (id) ids.push(id);
    } else if (token.type === "text") text.push(readXstringText(name, token.value));
  }
  expect(ids).toEqual(["_x0000_s1025"]);
  expect(text).toEqual(["_x0041_���😀", "�", "_x0041_�"]);
});

it.each(["standard", "x14"] as const)("preserves %s validation messages and formula text", dialect => {
  const base = workbook();
  const source: XlsxCoreWorkbookRecord = {...base, sheets: [{...base.sheets[0]!, dataValidations: [{dialect,
    ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}], type: "custom", formula1: 'A1="a\rb\u0001_x0041_z"',
    allowBlank: false, showDropDown: false, showInputMessage: true, showErrorMessage: true, errorStyle: "stop",
    promptTitle: "a\rb\u0001_x0041_z", prompt: "a\rb\u0001_x0041_z", errorTitle: "a\rb\u0001_x0041_z", error: "a\rb\u0001_x0041_z"}]}]};
  const decoded = decodeXlsxCoreWorkbook(encodeXlsxCoreWorkbook(source));
  expect(decoded.workbook.sheets).toHaveLength(1);
  expect(decoded.workbook.sheets[0]?.dataValidations).toEqual([{dialect,
    ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}], type: "custom", formula1: 'A1="a\rb\u0001_x0041_z"',
    allowBlank: false, showDropDown: false, showInputMessage: true, showErrorMessage: true, errorStyle: "stop",
    promptTitle: "a\rb\u0001_x0041_z", prompt: "a\rb\u0001_x0041_z", errorTitle: "a\rb\u0001_x0041_z", error: "a\rb\u0001_x0041_z"}]);
  expect(decoded.warnings).toEqual([]);
});

it("exports non-ST_Xstring fields with one warning per kind and retains every object", () => {
  const base = workbook([{row: 0, col: 0, value: {kind: "number", value: 1}}]);
  const source: XlsxCoreWorkbookRecord = {...base, commentPersons: [{id: "11111111-1111-4111-8111-111111111111", displayName: "Person"}], sheets: [{...base.sheets[0]!,
    charts: [0, 1].map(index => ({name: `Chart${index}`, type: "column", zIndex: index,
      anchor: {row: 3, col: index * 4, offsetX: 0, offsetY: 0, width: 300, height: 200},
      title: "_x0041_\u0001", showTitle: true, showLegend: false, showCategoryAxis: true, showValueAxis: true, showGridlines: true,
      series: [{valuesSource: {sheetIndex: 0, range: {start: {row: 0, col: 0}, end: {row: 0, col: 0}}}}]})),
    threadedComments: [{row: 0, col: 0, id: "22222222-2222-4222-8222-222222222222", personId: "11111111-1111-4111-8111-111111111111", createdAt: "2026-01-01T00:00:00.000Z", text: "_x0041_\u0002"}],
    notes: [{row: 0, col: 0, author: "Author", text: "Note"}],
    hyperlinks: [{range: {start: {row: 0, col: 0}, end: {row: 0, col: 0}}, externalTarget: "https://example.com/_x0041_\u0001"}],
  }]};
  const warnings: unknown[] = [];
  const pkg = encodeXlsxCoreWorkbook(source, warning => warnings.push(warning));
  expect(warnings).toEqual([
    {code: "unsupported-content", sheetName: "Strings", message: "Replaced forbidden XML characters in {http://schemas.openxmlformats.org/package/2006/relationships}:Relationship@Target with U+FFFD during export."},
    {code: "unsupported-content", sheetName: "Strings", message: "Replaced forbidden XML characters in threadedComment:text#text with U+FFFD during export."},
    {code: "unsupported-content", sheetName: "Strings", message: "Replaced forbidden XML characters in a:t#text with U+FFFD during export."},
  ]);
  const decoded = decodeXlsxCoreWorkbook(pkg);
  expect(decoded.workbook.sheets).toHaveLength(1);
  const sheet = decoded.workbook.sheets[0]!;
  expect(sheet.charts).toHaveLength(2);
  expect(sheet.charts?.map(chart => chart.title)).toEqual(["_x0041_�", "_x0041_�"]);
  expect(sheet.threadedComments).toEqual([{row: 0, col: 0, id: "22222222-2222-4222-8222-222222222222", personId: "11111111-1111-4111-8111-111111111111", createdAt: "2026-01-01T00:00:00.000Z", text: "_x0041_�"}]);
  expect(sheet.hyperlinks).toEqual([{range: {start: {row: 0, col: 0}, end: {row: 0, col: 0}}, externalTarget: "https://example.com/_x0041_�"}]);
  const vml = new TextDecoder().decode(pkg.parts.get("xl/drawings/vmlDrawing1.vml"));
  expect(vml).toContain('id="_x0000_t202"');
  expect(vml).toContain('id="_x0000_s1025"');
  expect(sheet.notes).toEqual([{row: 0, col: 0, author: "Author", text: "Note"}]);
  expect(decoded.warnings).toEqual([]);
});

it("preserves NUL beside literal ampersands in header and footer text over two round trips", () => {
  const base = workbook();
  let source: XlsxCoreWorkbookRecord = {...base, sheets: [{...base.sheets[0]!, printSettings: {
    orientation: "portrait", paperSize: {kind: "preset", id: "a4"}, margins: {kind: "preset", id: "normal"},
    scaling: {kind: "actual"}, printGridlines: false, printHeadings: false,
    headerFooter: {header: {left: {kind: "text", text: "\u0000&\u0000&&\u0000&L"}}, footer: {right: {kind: "text", text: "&&\u0000&\u0000"}}},
  }}]};
  for (let round = 0; round < 2; round++) {
    const decoded = decodeXlsxCoreWorkbook(encodeXlsxCoreWorkbook(source));
    expect(decoded.warnings).toEqual([]);
    expect(decoded.workbook.sheets).toHaveLength(1);
    expect(decoded.workbook.sheets[0]?.printSettings?.headerFooter).toEqual({
      header: {left: {kind: "text", text: "\u0000&\u0000&&\u0000&L"}}, footer: {right: {kind: "text", text: "&&\u0000&\u0000"}},
    });
    source = decoded.workbook;
  }
});

function captionWorkbook(): XlsxCoreWorkbookRecord {
  const base = workbook([{row: 0, col: 0, value: {kind: "string", value: "Amount"}}, {row: 1, col: 0, value: {kind: "number", value: 10}, styleIndex: 1}]);
  return {...base, styles: [{}, {numberFormat: '"a\rb\u0001_x0041_z"0'}],
    pivotCaches: [{cacheId: 1, source: {kind: "range", sheetIndex: 0, range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}},
      refreshOnLoad: false, fields: [{name: "Amount", sharedItems: []}], records: [[{kind: "number", value: 10}]]}],
    sheets: [{...base.sheets[0]!, pivotTables: [{name: "Report", cacheId: 1, fieldCount: 1, dataFieldCount: 1,
      location: {start: {row: 4, col: 0}, end: {row: 5, col: 0}}, rowFieldIndexes: [], columnFieldIndexes: [], reportFieldIndexes: [], filters: [],
      dataFields: [{fieldIndex: 0, name: "\r\u0001Caption\u0001\r", aggregation: "sum"}], grandTotalMode: "off", subtotalFieldIndexes: [], reportLayout: "tabular",
      showItemsWithNoDataFieldIndexes: [], sort: [], style: {styleId: "none", showRowHeaders: true, showColumnHeaders: true, bandedRows: false, bandedColumns: false}}],
      charts: [{name: "Chart", type: "column", zIndex: 1, anchor: {row: 8, col: 0, offsetX: 0, offsetY: 0, width: 300, height: 200},
        showTitle: false, showLegend: false, showCategoryAxis: true, showValueAxis: true, showGridlines: true,
        series: [{name: "\r\u0001Caption\u0001\r", valuesSource: {sheetIndex: 0, range: {start: {row: 1, col: 0}, end: {row: 1, col: 0}}}}],
        axes: {primaryValue: {numberFormat: '\r"a\u0001_x0041_z"0\r'}}, dataLabels: {numberFormat: '\r"a\u0001_x0041_z"0\r'},
      }],
    }],
  };
}

it.each(["pivot caption", "series name", "axis format", "label format"])("preserves boundary CR and controls in %s", target => {
  const first = encodeXlsxCoreWorkbook(captionWorkbook());
  const decoded = decodeXlsxCoreWorkbook(first);
  expect(decoded.warnings).toEqual([]);
  expect(decoded.workbook.sheets).toHaveLength(1);
  const sheet = decoded.workbook.sheets[0]!;
  expect(sheet.pivotTables).toHaveLength(1);
  if (target === "pivot caption") expect(sheet.pivotTables?.[0]?.dataFields).toEqual([{fieldIndex: 0, name: "\r\u0001Caption\u0001\r", aggregation: "sum", valueCalculation: "normal"}]);
  expect(sheet.charts).toHaveLength(1);
  expect(sheet.charts?.[0]?.series).toHaveLength(1);
  if (target === "series name") expect(sheet.charts?.[0]?.series[0]?.name).toBe("\r\u0001Caption\u0001\r");
  if (target === "axis format") expect(sheet.charts?.[0]?.axes?.primaryValue?.numberFormat).toBe('\r"a\u0001_x0041_z"0\r');
  if (target === "label format") expect(sheet.charts?.[0]?.dataLabels?.numberFormat).toBe('\r"a\u0001_x0041_z"0\r');
  const second = encodeXlsxCoreWorkbook(decoded.workbook);
  expect(encodeXlsxCoreWorkbook(decodeXlsxCoreWorkbook(second).workbook).parts).toEqual(second.parts);
});

it.each(["range", "table"] as const)("escapes and retains a pivot worksheetSource %s binding literally", kind => {
  const base = captionWorkbook();
  const source: XlsxCoreWorkbookRecord = {...base, pivotCaches: [{...base.pivotCaches![0]!, source: kind === "range"
    ? {kind: "range", sheetIndex: 0, range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}}
    : {kind: "table", tableName: "\rT\u0001_x0041_\r"}}], sheets: [{...base.sheets[0]!, name: "S\r\u0001_x0041_", charts: [],
      tables: [{id: 1, name: "\rT\u0001_x0041_\r", hasHeaders: true, showTotals: false, showFilterButtons: false,
        range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, columns: [{id: 1, name: "Amount"}],
        style: {name: "\rStyle\u0001\r", firstColumn: false, lastColumn: false, bandedRows: false, bandedColumns: false}}],
    }]};
  const first = encodeXlsxCoreWorkbook(source);
  const xml = new TextDecoder().decode(first.parts.get("xl/pivotCache/pivotCacheDefinition1.xml"));
  expect(xml.match(/<worksheetSource[^>]*\/>/g)).toEqual([kind === "range"
    ? '<worksheetSource ref="A1:A2" sheet="S_x000D__x0001__x005F_x0041_"/>'
    : '<worksheetSource name="_x000D_T_x0001__x005F_x0041__x000D_"/>']);
  const decoded = decodeXlsxCoreWorkbook(first);
  expect(decoded.warnings).toEqual([]);
  expect(decoded.workbook.pivotCaches).toHaveLength(1);
  expect(decoded.workbook.pivotCaches?.[0]?.source).toEqual(kind === "range"
    ? {kind: "range", sheetIndex: 0, range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}}
    : {kind: "table", tableName: "\rT\u0001_x0041_\r"});
  expect(decoded.workbook.sheets).toHaveLength(1);
  expect(decoded.workbook.sheets[0]?.name).toBe("S\r\u0001_x0041_");
  expect(decoded.workbook.sheets[0]?.tables).toHaveLength(1);
  expect(decoded.workbook.sheets[0]?.tables?.[0]?.style.name).toBe("\rStyle\u0001\r");
});

it("escapes numeric chart cache formatCode XML literally", () => {
  const pkg = encodeXlsxCoreWorkbook(captionWorkbook());
  const xml = new TextDecoder().decode(pkg.parts.get("xl/charts/chart1.xml"));
  expect(xml.match(/<c:formatCode>[^<]*<\/c:formatCode>/g)).toEqual(['<c:formatCode>"a_x000D_b_x0001__x005F_x0041_z"0</c:formatCode>']);
});

it("preserves decoded protection algorithm boundary characters", () => {
  const base = workbook();
  const source: XlsxCoreWorkbookRecord = {...base, sheets: [{...base.sheets[0]!, protection: {
    permissions: {selectLockedCells: true, selectUnlockedCells: true, formatCells: false, formatColumns: false, formatRows: false, insertColumns: false, insertRows: false, insertHyperlinks: false, deleteColumns: false, deleteRows: false, sort: false, autoFilter: false, pivotTables: false, editObjects: false, editScenarios: false},
    verifier: {kind: "modern", algorithm: "\rSHA-512\u0001\r", hashValue: "AQ==", saltValue: "Ag==", spinCount: 1},
  }}]};
  const decoded = decodeXlsxCoreWorkbook(encodeXlsxCoreWorkbook(source));
  expect(decoded.workbook.sheets).toHaveLength(1);
  expect(decoded.workbook.sheets[0]?.protection?.verifier).toEqual({kind: "modern", algorithm: "\rSHA-512\u0001\r", hashValue: "AQ==", saltValue: "Ag==", spinCount: 1});
});
