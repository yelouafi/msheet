import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {RuntimeWorkbookXlsxAdapter, prepareRuntimeXlsxWorkbook} from "../runtime";
import {formulaCell as cachedCell, formulaResultFixture as cachedFixture} from "./fixtures/formula-result-ooxml";

function formulaCell(address: string, expression: string, cached?: string, attributes = "") {
  return cachedCell(address, expression, cached, `${attributes} cm="1"`, `t="array" ref="${address}"`);
}
function formulaResultFixture(sheets: Parameters<typeof cachedFixture>[0], options: Parameters<typeof cachedFixture>[1] = {}) {
  return cachedFixture(sheets, {dynamicArrays: true, ...options});
}
const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
const regional = {locale: "fr-FR", functionLanguage: "fr" as const, dateOrderPreference: "dmy" as const,
  decimalSeparator: ",", thousandsSeparator: " ", currencySymbol: "€"};
const hint = {severity: "warning", code: "regional-settings-hint",
  message: "The file appears to have been calculated with different decimal/thousands separators. Check the workbook's regional settings."};
const commaCells = `<row r="1"><c r="A1"><v>1.5</v></c>${formulaCell("B1", 'TEXT(A1,"General")', "1,5", 't="str"')}${formulaCell("C1", "FIXED(A1,2,TRUE())", "1,50", 't="str"')}${formulaCell("D1", 'A1&""', "1,5", 't="str"')}</row>`;
const fixture = () => formulaResultFixture([{name: "S", cells: commaCells}, {name: "Other", cells: commaCells}]);

it("uses regional import settings for the first TEXT, FIXED and concatenation calculation", async () => {
  const imported = await new RuntimeWorkbookXlsxAdapter({...options, importSettings: regional}).import(await fixture());
  expect(imported.document.settings).toEqual({...regional, workbookName: null});
  expect(imported.document.sheetOrder).toHaveLength(2);
  for (const id of imported.document.sheetOrder) {
    expect(imported.document.results.cells[id].map(cell => cell.data.value)).toEqual([
      {kind: "number", value: 1.5}, "1,5", "1,50", "1,5",
    ]);
  }
  expect(imported.diagnostics).toEqual([]);
});
it("keeps no-input defaults, per-sheet warnings and exactly one workbook regional hint", async () => {
  const imported = await new RuntimeWorkbookXlsxAdapter(options).import(await fixture());
  expect(imported.document.settings).toEqual({locale: "en-US", functionLanguage: "", dateOrderPreference: "browser",
    decimalSeparator: "", thousandsSeparator: "", currencySymbol: "", workbookName: null});
  expect(imported.diagnostics).toEqual([
    {severity: "warning", code: "formula-result", sheetName: "S", message: "3 formula(s) compute differently than the results saved in the file (for example B1, C1, D1). msheet shows its own results."},
    {severity: "warning", code: "formula-result", sheetName: "Other", message: "3 formula(s) compute differently than the results saved in the file (for example B1, C1, D1). msheet shows its own results."}, hint,
  ]);
});
it.each([" ", "\u00a0", "\u202f", "'"])("recognizes grouping separator %j", async separator => {
  const bytes = await formulaResultFixture([{name: "S", cells: `<row r="1">${formulaCell("A1", 'TEXT(1234.5,"#,##0.00")', `1${separator}234,50`, 't="str"')}</row>`}]);
  const imported = await new RuntimeWorkbookXlsxAdapter(options).import(bytes);
  expect(imported.document.results.cells["sheet-1"]).toHaveLength(1);
  expect(imported.document.results.cells["sheet-1"][0].data.value).toBe("1,234.50");
  expect(imported.diagnostics.map(item => item.code)).toEqual(["formula-result", "regional-settings-hint"]);
});
it("recognizes the reverse direction with French settings and English caches", async () => {
  const bytes = await formulaResultFixture([{name: "S", cells: `<row r="1">${formulaCell("A1", 'TEXT(1.5,"General")', "1.5", 't="str"')}</row>`}]);
  const imported = await new RuntimeWorkbookXlsxAdapter({...options, importSettings: regional}).import(bytes);
  expect(imported.document.results.cells["sheet-1"]).toHaveLength(1);
  expect(imported.document.results.cells["sheet-1"][0].data.value).toBe("1,5");
  expect(imported.diagnostics.map(item => item.code)).toEqual(["formula-result", "regional-settings-hint"]);
});
it.each([
  {expression: '"item 2"', cached: "item 3", attributes: 't="str"', codes: ["formula-result"]},
  {expression: '"cost 2"', cached: "item 2", attributes: 't="str"', codes: ["formula-result"]},
  {expression: "2", cached: "3", attributes: "", codes: ["formula-result", "regional-settings-hint"]},
  {expression: "TRUE()", cached: "0", attributes: 't="b"', codes: ["formula-result", "regional-settings-hint"]},
  {expression: "1/0", cached: "#N/A", attributes: 't="e"', codes: ["formula-result", "regional-settings-hint"]},
  {expression: '"cat"', cached: "dog", attributes: 't="str"', codes: ["formula-result", "regional-settings-hint"]},
])("applies the digit-bearing text blocker rule: $expression", async ({expression, cached, attributes, codes}) => {
  const bytes = await formulaResultFixture([{name: "S", cells: `${commaCells}<row r="2">${formulaCell("A2", expression, cached, attributes)}</row>`}]);
  const imported = await new RuntimeWorkbookXlsxAdapter(options).import(bytes);
  expect(imported.diagnostics.map(item => item.code)).toEqual(codes);
});
it.each([
  {expression: '"cat"', cached: "item 2", values: ["1.5", "cat"]},
  {expression: '"item 2"', cached: "cat", values: ["1.5", "item 2"]},
])("keeps the regional hint when only one side of another text mismatch has digits: $expression", async ({expression, cached, values}) => {
  const bytes = await formulaResultFixture([{name: "S", cells: `<row r="1">${formulaCell("A1", 'TEXT(1.5,"General")', "1,5", 't="str"')}${formulaCell("B1", expression, cached, 't="str"')}</row>`}]);
  const imported = await new RuntimeWorkbookXlsxAdapter(options).import(bytes);
  expect(imported.document.sheetOrder).toEqual(["sheet-1"]);
  expect(imported.document.results.cells["sheet-1"].map(cell => cell.data.value)).toEqual(values);
  expect(imported.diagnostics).toEqual([
    {severity: "warning", code: "formula-result", sheetName: "S", message: "2 formula(s) compute differently than the results saved in the file (for example A1, B1). msheet shows its own results."},
    hint,
  ]);
});
it.each([{calcPr: 'fullCalcOnLoad="1"'}, {calcPr: 'calcMode="manual"'}, {externalLink: true}])(
  "does not hint when comparison is skipped: %j", async fixtureOptions => {
    const bytes = await formulaResultFixture([{name: "S", cells: commaCells}], fixtureOptions);
    const imported = await new RuntimeWorkbookXlsxAdapter(options).import(bytes);
    expect(imported.diagnostics.filter(item => item.code === "formula-result" || item.code === "regional-settings-hint")).toEqual([]);
  });
it.each([{decimalSeparator: "1"}, {decimalSeparator: ",", thousandsSeparator: ","}, {workbookName: "x"}, {unknown: "x"}, {locale: "not_a_locale"}])(
  "rejects invalid settings before decoding or progress: %j", async importSettings => {
    const phases: string[] = [];
    const adapter = new RuntimeWorkbookXlsxAdapter({...options, importSettings});
    await expect(adapter.prepareImport(new Uint8Array(), {onProgress: phase => phases.push(phase)})).rejects.toThrow(TypeError);
    expect(phases).toEqual([]);
    await expect(prepareRuntimeXlsxWorkbook(new Uint8Array(), {...options, importSettings}, undefined,
      {onProgress: phase => phases.push(phase)})).rejects.toThrow(TypeError);
    expect(phases).toEqual([]);
  });
it("copies constructor settings and retains the XLSX preference-loss warning on export", async () => {
  const input = {...regional};
  const adapter = new RuntimeWorkbookXlsxAdapter({...options, importSettings: input});
  input.locale = "en-US";
  input.decimalSeparator = ".";
  const imported = await adapter.import(await fixture());
  expect(imported.document.settings).toEqual({...regional, workbookName: null});
  const exported = await adapter.export(imported.document);
  expect(exported.diagnostics).toEqual([{severity: "warning", code: "unsupported-content", message: "Custom workbook locale, formula language, input separators, date-entry order, currency preference and workbook name are not preserved in XLSX. Cell values, formulas and explicit cell formats are exported separately."}]);
  const reopened = await new RuntimeWorkbookXlsxAdapter(options).import(exported.bytes);
  expect(reopened.document.settings).toEqual({locale: "en-US", functionLanguage: "", dateOrderPreference: "browser",
    decimalSeparator: "", thousandsSeparator: "", currencySymbol: "", workbookName: null});
});
it("blocks the workbook hint when a different sheet has non-regional digit-bearing text", async () => {
  const bytes = await formulaResultFixture([{name: "S", cells: commaCells},
    {name: "Blocker", cells: `<row r="1">${formulaCell("A1", '"item 2"', "item 3", 't="str"')}</row>`}]);
  const imported = await new RuntimeWorkbookXlsxAdapter(options).import(bytes);
  expect(imported.diagnostics.map(item => ({code: item.code, sheetName: item.sheetName}))).toEqual([
    {code: "formula-result", sheetName: "S"}, {code: "formula-result", sheetName: "Blocker"},
  ]);
});
it("does not hint for numeric mismatches without qualifying text", async () => {
  const bytes = await formulaResultFixture([{name: "S", cells: `<row r="1">${formulaCell("A1", "2", "3")}</row>`}]);
  const imported = await new RuntimeWorkbookXlsxAdapter(options).import(bytes);
  expect(imported.diagnostics.map(item => item.code)).toEqual(["formula-result"]);
});
it.each([
  {expression: '{"1.5","item 2"}', cached: "1,5", attributes: 't="str"', child: "item 3", codes: ["formula-result", "regional-settings-hint"]},
  {expression: '{2,"1.5"}', cached: "3", attributes: "", child: "1,5", codes: ["formula-result"]},
])("uses only the first differing spill pair: $expression", async ({expression, cached, attributes, child, codes}) => {
  const bytes = await formulaResultFixture([{name: "S", cells: `<row r="1">${cachedCell("A1", expression, cached, `${attributes} cm="1"`, 't="array" ref="A1:B1"')}<c r="B1" t="str"><v>${child}</v></c></row>`}]);
  const imported = await new RuntimeWorkbookXlsxAdapter(options).import(bytes);
  expect(imported.document.results.cells["sheet-1"]).toHaveLength(2);
  expect(imported.diagnostics.map(item => item.code)).toEqual(codes);
});
