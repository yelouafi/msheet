import {expect, it} from "vitest";
import {createOoxmlPackage} from "@msheet/ooxml";
import {decodeXlsxCoreWorkbook, encodeXlsxCoreWorkbook, XlsxWorkbookFormatError, type XlsxCoreFilterDateGroupRecord, type XlsxCoreWorkbookRecord} from "../index";

const groups: XlsxCoreFilterDateGroupRecord[] = [
  {grouping: "second", year: 2024, month: 3, day: 15, hour: 18, minute: 2, second: 3},
  {grouping: "minute", year: 2024, month: 3, day: 15, hour: 18, minute: 2},
  {grouping: "hour", year: 2024, month: 3, day: 15, hour: 18},
  {grouping: "day", year: 1900, month: 2, day: 29},
  {grouping: "month", year: 1900, month: 1},
  {grouping: "year", year: 1},
];
function workbook(dateGroups: readonly XlsxCoreFilterDateGroupRecord[], mixed = false): XlsxCoreWorkbookRecord {
  return {dateSystem: "1900", calculationMode: "automatic", fullCalculationOnLoad: false, styles: [{}], sheets: [{
    name: "Generated", visibility: "visible", showGridlines: true, frozenRows: 0, frozenColumns: 0, rows: [], columns: [], merges: [], cells: [],
    autoFilter: {range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, columns: [{col: 0, criterion: {
      kind: "values", values: mixed ? ["Tea", "45366"] : [], includeBlank: mixed, dateGroups,
    }}]},
  }]};
}
it.each([false, true])("standalone records round-trip every depth with mixed=%s and schema order", mixed => {
  const source = workbook(groups, mixed), encoded = encodeXlsxCoreWorkbook(source);
  const xml = new TextDecoder().decode(encoded.parts.get("xl/worksheets/sheet1.xml"));
  expect(xml.match(/<dateGroupItem\b/g)).toHaveLength(6);
  expect(xml).toContain('<dateGroupItem dateTimeGrouping="year" year="1"/>');
  expect(xml).toContain('<dateGroupItem dateTimeGrouping="hour" day="15" hour="18" month="3" year="2024"/>');
  if (mixed) {
    expect(xml.match(/<filter val=/g)).toHaveLength(2);
    expect(xml.indexOf('<filter val="45366"')).toBeLessThan(xml.indexOf("<dateGroupItem"));
  }
  expect(decodeXlsxCoreWorkbook(createOoxmlPackage(encoded.parts)).workbook.sheets[0].autoFilter).toEqual(source.sheets[0].autoFilter);
});

const fields = ["year", "month", "day", "hour", "minute", "second"] as const;
const malformed: Record<string, unknown>[] = [{grouping: "week", year: 2024}, {year: 2024}];
for (const [index, field] of fields.entries()) {
  const missing: Record<string, unknown> = {...groups[0]}; delete missing[field]; malformed.push(missing);
  const [minimum, maximum] = [[1, 9999], [1, 12], [1, 31], [0, 23], [0, 59], [0, 59]][index];
  for (const value of [minimum - 1, maximum + 1, minimum + 0.5, "bad"])
    malformed.push({...groups[0], [field]: value});
  if (index > 0) malformed.push({grouping: "year", year: 2024, [field]: minimum});
}
it.each(malformed)("reader marks and standalone writer rejects malformed record %j", record => {
  const write = () => encodeXlsxCoreWorkbook(workbook([record as unknown as XlsxCoreFilterDateGroupRecord]));
  expect(write).toThrow(XlsxWorkbookFormatError);
  expect(write).toThrow(expect.objectContaining({code: "invalid-file", message: "An auto-filter contains an invalid date group."}));
  const parts = new Map(encodeXlsxCoreWorkbook(workbook([])).parts);
  const path = "xl/worksheets/sheet1.xml", xml = new TextDecoder().decode(parts.get(path));
  const attributes = Object.entries(record).map(([key, value]) => `${key === "grouping" ? "dateTimeGrouping" : key}="${value}"`).join(" ");
  parts.set(path, new TextEncoder().encode(xml.replace('<filters/>', `<filters><filter val="Tea"/><dateGroupItem ${attributes}/></filters>`)));
  const filter = decodeXlsxCoreWorkbook(createOoxmlPackage(parts)).workbook.sheets[0].autoFilter;
  expect(filter?.columns).toEqual([]);
  expect(filter?.unsupportedColumns).toEqual([{col: 0, kinds: ["dateGroup"]}]);
});
