import {expect, it} from "vitest";
import {createOoxmlPackage} from "@msheet/ooxml";
import {decodeXlsxCoreWorkbook, encodeXlsxCoreWorkbook, type XlsxCoreWorkbookRecord} from "../index";

const cases = [
  ['<customFilters><customFilter val="1"/><customFilter val="2"/><customFilter val="3"/></customFilters>', ["extraComparisons"]],
  ['<filters><filter val="Tea"/></filters><customFilters><customFilter val="Tea"/></customFilters>', ["multipleCriteria"]],
  ['<customFilters><customFilter val="Tea"/></customFilters><filters><filter val="Tea"/></filters>', ["multipleCriteria"]],
  ['<dynamicFilter type="aboveAverage"/>', ["dynamic"]],
  ['<top10 val="10"/>', ["top10"]],
  ['<iconFilter iconSet="3Arrows" iconId="0"/>', ["icon"]],
  ['<dynamicFilter type="aboveAverage"/><filters><filter val="Tea"/></filters>', ["dynamic", "multipleCriteria"]],
  ['<filters><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><mc:Choice Requires="x14"><x14:filter val="Tea"/></mc:Choice><mc:Fallback/></mc:AlternateContent></filters>', ["extension"]],
  ['<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><mc:Choice Requires="x14"><x14:iconFilter iconSet="3Arrows" iconId="0"/></mc:Choice><mc:Fallback><customFilters><customFilter val="Tea"/></customFilters></mc:Fallback></mc:AlternateContent>', ["extension"]],
] as const;
function decode(owner: "range" | "table", columns: string) {
  const range = {start: {row: 0, col: 0}, end: {row: 3, col: 1}};
  const source: XlsxCoreWorkbookRecord = {dateSystem: "1900", calculationMode: "automatic", fullCalculationOnLoad: false, styles: [{}],
    sheets: [{name: "Generated", visibility: "visible", showGridlines: true, frozenRows: 0, frozenColumns: 0,
      rows: [], columns: [], merges: [], cells: [], ...(owner === "range" ? {autoFilter: {range, columns: []}} : {}),
      ...(owner === "table" ? {tables: [{id: 1, name: "GeneratedTable", range, hasHeaders: true, showTotals: false, showFilterButtons: true,
        columns: [{id: 1, name: "Drink"}, {id: 2, name: "Amount"}], autoFilter: {range, columns: []},
        style: {firstColumn: false, lastColumn: false, bandedRows: false, bandedColumns: false}}]} : {})}]};
  const parts = new Map(encodeXlsxCoreWorkbook(source).parts);
  const path = owner === "range" ? "xl/worksheets/sheet1.xml" : "xl/tables/table1.xml";
  const xml = new TextDecoder().decode(parts.get(path));
  const changed = xml.replace(/<autoFilter\b[^>]*\/>/, `<autoFilter ref="A1:B4">${columns}</autoFilter>`);
  expect(changed).not.toBe(xml);
  parts.set(path, new TextEncoder().encode(changed));
  const decoded = decodeXlsxCoreWorkbook(createOoxmlPackage(parts));
  expect(decoded.warnings).toEqual([]);
  return owner === "range" ? decoded.workbook.sheets[0].autoFilter : decoded.workbook.sheets[0].tables?.[0].autoFilter;
}
for (const owner of ["range", "table"] as const) {
  it.each(cases)(`${owner} records unsupported criteria without a clean partial column: %s`, (xml, kinds) => {
    expect(decode(owner, `<filterColumn colId="0">${xml}</filterColumn>`)).toEqual({
      range: {start: {row: 0, col: 0}, end: {row: 3, col: 1}}, columns: [], unsupportedColumns: [{col: 0, kinds}],
    });
  });
  it.each(['<filters blank="1"/>', '<filters><filter val="Tea"/></filters>'])(`${owner} retains clean values without markers: %s`, xml => {
    expect(decode(owner, `<filterColumn colId="0">${xml}</filterColumn>`)).toEqual({
      range: {start: {row: 0, col: 0}, end: {row: 3, col: 1}},
      columns: [{col: 0, criterion: {kind: "values", values: xml.includes("Tea") ? ["Tea"] : [], includeBlank: !xml.includes("Tea")}}],
    });
  });
  it("rejects duplicate colIds including unsupported-only and button-only columns", () => {
    expect(() => decode(owner, '<filterColumn colId="0"><top10 val="10"/></filterColumn><filterColumn colId="0"><filters blank="1"/></filterColumn>'))
      .toThrow("An auto-filter contains duplicate filter-column metadata.");
    expect(() => decode(owner, '<filterColumn colId="0"/><filterColumn colId="0"><top10 val="10"/></filterColumn>'))
      .toThrow("An auto-filter contains duplicate filter-column metadata.");
  });
}

for (const owner of ["range", "table"] as const) {
  it.each(["", ' calendarType="gregorian"', ' calendarType="gregorianUs"', ' calendarType="gregorianMeFrench"', ' calendarType="gregorianArabic"', ' calendarType="gregorianXlitEnglish"', ' calendarType="gregorianXlitFrench"', ' calendarType="none"'])(`${owner} reads mixed groups in file order with calendar %s`, calendar => {
    expect(decode(owner, `<filterColumn colId="0"><filters blank="1"${calendar}><dateGroupItem year="2024" month="3" dateTimeGrouping="month"/><filter val="Tea"/><dateGroupItem year="2025" dateTimeGrouping="year"/></filters></filterColumn>`)).toEqual({
      range: {start: {row: 0, col: 0}, end: {row: 3, col: 1}},
      columns: [{col: 0, criterion: {kind: "values", values: ["Tea"], includeBlank: true,
        dateGroups: [{grouping: "month", year: 2024, month: 3}, {grouping: "year", year: 2025}]}}],
    });
  });
  it.each([
    ['year="2024" dateTimeGrouping="week"', "dateGroup"],
    ['year="2024" dateTimeGrouping="month"', "dateGroup"],
    ['year="2024.5" dateTimeGrouping="year"', "dateGroup"],
    ['year="0" dateTimeGrouping="year"', "dateGroup"],
    ['year="10000" dateTimeGrouping="year"', "dateGroup"],
    ['year="2024" month="13" dateTimeGrouping="month"', "dateGroup"],
    ['year="2024" month="1" dateTimeGrouping="year"', "dateGroup"],
    ['year="2024" dateTimeGrouping="year"', "calendar"],
  ])(`${owner} marks malformed or non-Gregorian groups: %s`, (attributes, kind) => {
    expect(decode(owner, `<filterColumn colId="0"><filters${kind === "calendar" ? ' calendarType="thai"' : ""}><dateGroupItem ${attributes}/></filters></filterColumn>`)).toEqual({
      range: {start: {row: 0, col: 0}, end: {row: 3, col: 1}}, columns: [], unsupportedColumns: [{col: 0, kinds: [kind]}],
    });
  });
}

it("a non-Gregorian calendar with no groups leaves ordinary values represented", () => {
  expect(decode("range", '<filterColumn colId="0"><filters calendarType="thai"><filter val="Tea"/></filters></filterColumn>')?.columns)
    .toEqual([{col: 0, criterion: {kind: "values", values: ["Tea"], includeBlank: false}}]);
});
