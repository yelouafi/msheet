import {expect, it} from "vitest";
import {createOoxmlPackage, readOoxmlArchive, writeOoxmlArchive} from "@msheet/ooxml";
import {encodeXlsxCoreWorkbook, type XlsxCoreFilterDateGroupRecord, type XlsxCoreWorkbookRecord} from "@msheet/xlsx";
import {loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {formulaResultFixture} from "./fixtures/formula-result-ooxml";
import {RuntimeWorkbookXlsxAdapter} from "../runtime";

const adapter = new RuntimeWorkbookXlsxAdapter();
const month = '<dateGroupItem year="2024" month="3" dateTimeGrouping="month"/>';
const criterion = {type: "oneOf", values: [], dateGroups: [{grouping: "month", year: 2024, month: 3}]};
type Owner = "range" | "table";
async function fixture(owner: Owner, options: {xml?: string; visibleGeneral?: boolean; unmatched?: boolean; uncached?: boolean; epoch?: boolean; columnStyle?: boolean; outline?: boolean; overlap?: boolean; valuesBlank?: boolean; modelInvalid?: boolean; cf?: boolean} = {}) {
  const formats = ["General", "m/d/yy", "0.00", "h:mm", "m/d/yy h:mm", "mmm-yy", "[$-F800]dddd\\,\\ mmmm\\ dd\\,\\ yyyy", "yyyy", "h:mm:ss"];
  const hidden = [2, 3, 4, 10, 12, 13, 14];
  const range = {start: {row: 0, col: 0}, end: {row: 14, col: 0}};
  const source: XlsxCoreWorkbookRecord = {dateSystem: options.epoch ? "1904" : "1900", calculationMode: "automatic", fullCalculationOnLoad: false,
    ...(options.cf ? {differentialStyles: [{numberFormat: "General"}, {numberFormat: "m/d/yyyy"}]} : {}),
    styles: formats.map(numberFormat => ({numberFormat})), sheets: [{name: "Month", visibility: "visible", showGridlines: true, frozenRows: 0, frozenColumns: 0,
      rows: hidden.filter(row => (!options.visibleGeneral || row !== 2) && (!options.valuesBlank || row !== 13)).map(index => ({index, hidden: true, ...(options.outline ? index === 2 ? {outlineLevel: 1} : index === 3 ? {collapsed: true} : {} : {})})),
      ...(options.cf ? {conditionalFormats: [1, 2].map((row, index) => ({ranges: [{start: {row, col: 0}, end: {row, col: 0}}],
        priority: index + 1, stopIfTrue: false, differentialStyleIndex: index, condition: {type: "formula" as const, expression: "TRUE"}}))} : {}),
      columns: options.columnStyle ? [{min: 0, max: 0, styleIndex: 1}] : [], merges: [],
      cells: [
        {row: 0, col: 0, value: {kind: "string", value: "Date"}},
        ...[1, 0, 2, 3, 1, 4, 5, 6, 7, 1, 1, 1, 0, 8].map((styleIndex, index) => ({row: index + 1, col: 0,
          ...(options.columnStyle && index === 1 ? {} : {styleIndex}),
          value: index === 9 ? {kind: "string" as const, value: options.overlap ? "text" : "45366"} : index === 12 ? undefined
            : {kind: "number" as const, value: options.epoch ? 0.5 : index === 4 ? 45366.75 : index === 11 ? 45383 : 45366},
          ...(index === 10 && !options.epoch ? {formula: {kind: "ordinary" as const, expression: "45366"}} : {}),
        })),
      ],
      ...(owner === "range" ? {autoFilter: {range, columns: []}} : {tables: [{id: 1, name: "Dates", range, hasHeaders: true, showTotals: false, showFilterButtons: true,
        columns: [{id: 1, name: "Date"}], autoFilter: {range, columns: []}, style: {firstColumn: false, lastColumn: false, bandedRows: false, bandedColumns: false}}]}),
    }]};
  const parts = new Map(encodeXlsxCoreWorkbook(source).parts);
  const path = owner === "range" ? "xl/worksheets/sheet1.xml" : "xl/tables/table1.xml";
  let xml = new TextDecoder().decode(parts.get(path));
  const groups = options.epoch ? '<dateGroupItem year="1904" month="1" day="1" dateTimeGrouping="day"/>' : options.unmatched || options.overlap || options.valuesBlank
    ? '<dateGroupItem year="2025" dateTimeGrouping="year"/>' : options.modelInvalid ? '<dateGroupItem year="1899" dateTimeGrouping="year"/>' : month;
  xml = xml.replace(/<autoFilter\b[^>]*\/>/, `<autoFilter ref="A1:A15"><filterColumn colId="0"><filters${options.valuesBlank ? ' blank="1"' : ""}>${options.overlap || options.valuesBlank ? '<filter val="45366"/>' : ""}${options.xml ?? groups}</filters></filterColumn></autoFilter>`);
  parts.set(path, new TextEncoder().encode(xml));
  if (options.uncached) {
    const sheet = new TextDecoder().decode(parts.get("xl/worksheets/sheet1.xml")).replace(/(<c r="A12"[^>]*>.*?<f[^>]*>.*?<\/f>)<v>[^<]*<\/v>/, "$1");
    parts.set("xl/worksheets/sheet1.xml", new TextEncoder().encode(sheet));
  }
  if (options.valuesBlank) {
    // m4: every visible row matches through values or blank, but no group matches.
    const sheet = new TextDecoder().decode(parts.get("xl/worksheets/sheet1.xml")).replace(/s="[1-8]"/g, 's="0"').replace('<v>45366.75</v>', '<v>45366</v>');
    parts.set("xl/worksheets/sheet1.xml", new TextEncoder().encode(sheet));
  }
  return adapter.import(await writeOoxmlArchive(createOoxmlPackage(parts)));
}
function filter(imported: Awaited<ReturnType<typeof fixture>>, owner: Owner) {
  expect(Object.keys(imported.document.sheets)).toEqual(["sheet-1"]);
  expect(Object.keys(imported.document.tables)).toEqual(owner === "table" ? ["xlsx-table-1-1"] : []);
  return (owner === "range" ? imported.document.sheets["sheet-1"].filters!.default : imported.document.tables["xlsx-table-1-1"].filter) ?? {criteria: {}, hiddenRows: {}};
}
for (const owner of ["range", "table"] as const) {
  it(`${owner} imports Excel Month literals and Reapply preserves the exact hidden rows`, async () => {
    const imported = await fixture(owner);
    expect(imported.diagnostics).toEqual([]);
    expect(filter(imported, owner).criteria).toEqual({0: criterion});
    expect(filter(imported, owner).hiddenRows).toEqual({2: true, 3: true, 4: true, 10: true, 12: true, 13: true, 14: true});
    expect(imported.document.sheets["sheet-1"].hiddenRows).toEqual({});
    const loaded = loadWorkbookRuntime(imported.document, {}, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      // Reapply commits when it clears a manual hide; the imported snapshot alone is a no-op.
      expect((await loaded.runtime.execute({kind: "filter.reapply", target: owner === "range" ? {kind: owner, sheetId: "sheet-1"} : {kind: owner, sheetId: "sheet-1", tableId: "xlsx-table-1-1"}})).status).toBe("unchanged");
      expect(loaded.runtime.snapshot().sheet("sheet-1").filteredRows).toEqual({2: true, 3: true, 4: true, 10: true, 12: true, 13: true, 14: true});
      expect(loaded.runtime.snapshot().sheet("sheet-1").hiddenRows).toEqual({});
      expect((await loaded.runtime.execute({kind: "sheet.setAxisVisibility", sheetId: "sheet-1", axis: "row", writes: [{index: 1, hidden: true}]})).status).toBe("committed");
      expect(loaded.runtime.snapshot().sheet("sheet-1").hiddenRows).toEqual({1: true});
      expect((await loaded.runtime.execute({kind: "filter.reapply", target: owner === "range" ? {kind: owner, sheetId: "sheet-1"} : {kind: owner, sheetId: "sheet-1", tableId: "xlsx-table-1-1"}})).status).toBe("committed");
      expect(loaded.runtime.snapshot().sheet("sheet-1").filteredRows).toEqual({2: true, 3: true, 4: true, 10: true, 12: true, 13: true, 14: true});
      expect(loaded.runtime.snapshot().sheet("sheet-1").hiddenRows).toEqual({});
      expect((await loaded.runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 2, col: 0, input: "2024-03-20"}]})).status).toBe("committed");
      expect(loaded.runtime.snapshot().authoredFormat("sheet-1", {row: 2, col: 0})).toEqual({displayFormat: "m/d/yy"});
      expect(loaded.runtime.snapshot().cell("sheet-1", {row: 2, col: 0})?.value).toEqual({kind: "number", value: 45371});
      expect((await loaded.runtime.execute({kind: "filter.reapply", target: owner === "range" ? {kind: owner, sheetId: "sheet-1"} : {kind: owner, sheetId: "sheet-1", tableId: "xlsx-table-1-1"}})).status).toBe("committed");
      expect(loaded.runtime.snapshot().sheet("sheet-1").filteredRows).toEqual({3: true, 4: true, 10: true, 12: true, 13: true, 14: true});
      expect(loaded.runtime.snapshot().sheet("sheet-1").hiddenRows).toEqual({});
    } finally {loaded.runtime.dispose();}
  });
  it.each([
    [{visibleGeneral: true}, "date groups that disagree with the rows shown in the file (the file may be out of date)"],
    [{unmatched: true}, "date groups no cell matches"],
    [{uncached: true}, "values msheet could not check (formulas without cached results)"],
    [{overlap: true}, "date groups no cell matches"],
    [{valuesBlank: true}, "date groups no cell matches"],
    [{modelInvalid: true}, "date groups msheet cannot read"],
  ])(`${owner} drops lossy groups %j`, async (options, label) => {
    const imported = await fixture(owner, options);
    expect(filter(imported, owner).criteria).toEqual({});
    expect(filter(imported, owner).hiddenRows).toEqual({});
    expect(imported.document.sheets["sheet-1"].hiddenRows).toEqual("visibleGeneral" in options
      ? {3: true, 4: true, 10: true, 12: true, 13: true, 14: true} : "valuesBlank" in options
        ? {2: true, 3: true, 4: true, 10: true, 12: true, 14: true} : {2: true, 3: true, 4: true, 10: true, 12: true, 13: true, 14: true});
    expect(imported.diagnostics).toHaveLength(1);
    expect(imported.diagnostics[0].message).toContain(label);
  });
  it(`${owner} accepts normalized 1904 day groups including serial 0.5`, async () => {
    const imported = await fixture(owner, {epoch: true});
    expect(imported.diagnostics).toEqual([]);
    expect(filter(imported, owner).criteria).toEqual({0: {type: "oneOf", values: [], dateGroups: [{grouping: "day", year: 1904, month: 1, day: 1}]}});
    const loaded = loadWorkbookRuntime(imported.document, {}, () => {});
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      await loaded.runtime.execute({kind: "filter.reapply", target: owner === "range" ? {kind: owner, sheetId: "sheet-1"} : {kind: owner, sheetId: "sheet-1", tableId: "xlsx-table-1-1"}});
      expect(loaded.runtime.snapshot().sheet("sheet-1").filteredRows).toEqual({2: true, 3: true, 4: true, 10: true, 13: true, 14: true});
      expect(loaded.runtime.snapshot().cell("sheet-1", {row: 1, col: 0})?.value).toEqual({kind: "number", value: 1462.5});
    } finally {loaded.runtime.dispose();}
  });
  it(`${owner} explicit default-style cell masks a date column after import and Reapply`, async () => {
    const imported = await fixture(owner, {columnStyle: true});
    expect(imported.diagnostics).toEqual([]);
    expect(filter(imported, owner).criteria).toEqual({0: criterion});
    const loaded = loadWorkbookRuntime(imported.document, {}, () => {});
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      expect(loaded.runtime.snapshot().authoredFormat("sheet-1", {row: 2, col: 0})).toEqual({});
      expect(loaded.runtime.snapshot().sheet("sheet-1").filteredRows).toEqual({2: true, 3: true, 4: true, 10: true, 12: true, 13: true, 14: true});
      await loaded.runtime.execute({kind: "filter.reapply", target: owner === "range" ? {kind: owner, sheetId: "sheet-1"} : {kind: owner, sheetId: "sheet-1", tableId: "xlsx-table-1-1"}});
      expect(loaded.runtime.snapshot().sheet("sheet-1").filteredRows).toEqual({2: true, 3: true, 4: true, 10: true, 12: true, 13: true, 14: true});
    } finally {loaded.runtime.dispose();}
  });
  it(`${owner} date groups ignore opposite imported conditional formats`, async () => {
    const imported = await fixture(owner, {cf: true});
    expect(imported.diagnostics).toEqual([]);
    expect(imported.document.sheets["sheet-1"].conditionalFormats).toHaveLength(2);
    expect(filter(imported, owner).criteria).toEqual({0: criterion});
    const loaded = loadWorkbookRuntime(imported.document, {}, () => {});
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      await loaded.runtime.execute({kind: "filter.reapply", target: owner === "range" ? {kind: owner, sheetId: "sheet-1"} : {kind: owner, sheetId: "sheet-1", tableId: "xlsx-table-1-1"}});
      expect(loaded.runtime.snapshot().sheet("sheet-1").filteredRows).toEqual({2: true, 3: true, 4: true, 10: true, 12: true, 13: true, 14: true});
    } finally {loaded.runtime.dispose();}
  });
  it(`${owner} outline-hidden nonmatching rows do not invalidate date groups`, async () => {
    const imported = await fixture(owner, {outline: true});
    expect(imported.diagnostics).toEqual([]);
    expect(filter(imported, owner).criteria).toEqual({0: criterion});
    expect(filter(imported, owner).hiddenRows).toEqual({3: true, 4: true, 10: true, 12: true, 13: true, 14: true});
  });
}

async function p3bFixture(represented = false) {
  const bytes = await formulaResultFixture([{name: "Values", cells:
    '<row r="1"><c r="A1" t="inlineStr"><is><t>Date</t></is></c></row>' +
    '<row r="2"><c r="A2"><v>45366</v></c></row>' +
    '<row r="3" hidden="1"><c r="A3" s="1"><v>45366</v></c></row>' +
    '<row r="4" hidden="1"><c r="A4" s="2"><v>45366</v></c></row>' +
    (represented ? '<row r="5"><c r="A5" s="1"><v>45658</v></c></row>' : ""),
    afterSheetData: `<autoFilter ref="A1:A${represented ? 5 : 4}"><filterColumn colId="0"><filters><filter val="45366"/><dateGroupItem year="2025" dateTimeGrouping="year"/></filters></filterColumn></autoFilter>`,
  }]);
  // The generated helper supplies General and date; append the probe's 0.00 style.
  const archive = await readOoxmlArchive(bytes), parts = new Map(archive.parts);
  const styles = new TextDecoder().decode(parts.get("xl/styles.xml")).replace('cellXfs count="2"', 'cellXfs count="3"')
    .replace('</cellXfs>', '<xf numFmtId="2" applyNumberFormat="1"/></cellXfs>');
  parts.set("xl/styles.xml", new TextEncoder().encode(styles));
  return adapter.import(await writeOoxmlArchive(createOoxmlPackage(parts)));
}

it("P3b retains the unmatchedDateGroup guard and the unchanged Excel hidden rows", async () => {
  const imported = await p3bFixture();
  expect(imported.document.sheets["sheet-1"].filters?.default.criteria).toEqual({});
  expect(imported.document.sheets["sheet-1"].filters?.default.hiddenRows).toEqual({});
  expect(imported.document.sheets["sheet-1"].hiddenRows).toEqual({2: true, 3: true});
  expect(imported.diagnostics).toHaveLength(1);
  expect(imported.diagnostics[0].message).toContain("date groups no cell matches");
});


it("P3b plus a visible 2025 date is represented and round-trips groups-only date matching", async () => {
  const imported = await p3bFixture(true);
  const expected = {0: {type: "oneOf", values: [45366], dateGroups: [{grouping: "year", year: 2025}]}};
  expect(imported.diagnostics).toEqual([]);
  expect(filter(imported, "range").criteria).toEqual(expected);
  expect(filter(imported, "range").hiddenRows).toEqual({2: true, 3: true});
  expect(imported.document.sheets["sheet-1"].hiddenRows).toEqual({});
  const loaded = loadWorkbookRuntime(imported.document, {}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  try {
    expect((await loaded.runtime.execute({kind: "filter.reapply", target: {kind: "range", sheetId: "sheet-1"}})).status).toBe("committed");
    // Excel hides the 0.00 row; msheet's known display-text limitation shows it on Reapply, without a diagnostic.
    expect(loaded.runtime.snapshot().sheet("sheet-1").filteredRows).toEqual({2: true});
    const exported = await adapter.export(loaded.runtime.snapshot().document());
    expect(exported.diagnostics).toEqual([]);
    const reimported = await adapter.import(exported.bytes);
    expect(reimported.diagnostics).toEqual([]);
    expect(filter(reimported, "range").criteria).toEqual(expected);
    expect(filter(reimported, "range").hiddenRows).toEqual({2: true});
    const roundTrip = loadWorkbookRuntime(reimported.document, {}, () => {});
    expect(roundTrip.status).toBe("loaded"); if (roundTrip.status !== "loaded") throw Error(roundTrip.message);
    try {
      expect((await roundTrip.runtime.execute({kind: "filter.reapply", target: {kind: "range", sheetId: "sheet-1"}})).status).toBe("unchanged");
      expect(roundTrip.runtime.snapshot().sheet("sheet-1").filteredRows).toEqual({2: true});
      expect(roundTrip.runtime.snapshot().sheet("sheet-1").hiddenRows).toEqual({});
    } finally {roundTrip.runtime.dispose();}
  } finally {loaded.runtime.dispose();}
});

async function groupColumnFixture(owner: Owner, cells: XlsxCoreWorkbookRecord["sheets"][number]["cells"],
  hidden: readonly number[], values: readonly string[], dateGroups: readonly XlsxCoreFilterDateGroupRecord[], dateSystem: "1900" | "1904" = "1900") {
  const range = {start: {row: 0, col: 0}, end: {row: 4, col: 0}};
  const autoFilter = {range, columns: [{col: 0, criterion: {kind: "values" as const, values, dateGroups, includeBlank: false}}]};
  const source: XlsxCoreWorkbookRecord = {dateSystem, calculationMode: "automatic", fullCalculationOnLoad: false,
    styles: [{}, {numberFormat: "m/d/yy"}], sheets: [{name: "Generated", visibility: "visible", showGridlines: true,
      frozenRows: 0, frozenColumns: 0, rows: hidden.map(index => ({index, hidden: true})), columns: [], merges: [],
      cells: [{row: 0, col: 0, value: {kind: "string", value: "Date"}}, ...cells],
      ...(owner === "range" ? {autoFilter} : {tables: [{id: 1, name: "Dates", range, hasHeaders: true, showTotals: false, showFilterButtons: true,
        columns: [{id: 1, name: "Date"}], autoFilter, style: {firstColumn: false, lastColumn: false, bandedRows: false, bandedColumns: false}}]}),
    }]};
  return adapter.import(await writeOoxmlArchive(createOoxmlPackage(encodeXlsxCoreWorkbook(source).parts)));
}
for (const owner of ["range", "table"] as const) {
  it(`${owner} cannot infer a grouped literal from date-classified cells alone`, async () => {
    const imported = await groupColumnFixture(owner, [
      {row: 1, col: 0, styleIndex: 1, value: {kind: "number", value: 45658}},
      {row: 2, col: 0, styleIndex: 1, value: {kind: "number", value: 45366}},
      {row: 3, col: 0, value: {kind: "number", value: 999}},
      {row: 4, col: 0, value: {kind: "number", value: 999}},
    ], [2, 3, 4], ["45366"], [{grouping: "year", year: 2025}]);
    expect(filter(imported, owner).criteria).toEqual({});
    expect(filter(imported, owner).hiddenRows).toEqual({});
    expect(imported.document.sheets["sheet-1"].hiddenRows).toEqual({2: true, 3: true, 4: true});
    expect(imported.diagnostics).toHaveLength(1);
    expect(imported.diagnostics[0].message).toContain("values that match no cell (e.g. formatted numbers such as 1,234)");
  });
  it(`${owner} represents numeric-looking text alternatives while keeping the unselected date hidden`, async () => {
    const imported = await groupColumnFixture(owner, [
      {row: 1, col: 0, styleIndex: 1, value: {kind: "number", value: 45658}},
      {row: 2, col: 0, value: {kind: "string", value: "45366"}},
      {row: 3, col: 0, styleIndex: 1, value: {kind: "number", value: 45366}},
      {row: 4, col: 0, value: {kind: "number", value: 999}},
    ], [3, 4], ["45366"], [{grouping: "year", year: 2025}]);
    expect(filter(imported, owner).criteria).toEqual({0: {type: "oneOf", values: ["45366"], dateGroups: [{grouping: "year", year: 2025}]}});
    expect(filter(imported, owner).hiddenRows).toEqual({3: true, 4: true});
    expect(imported.document.sheets["sheet-1"].hiddenRows).toEqual({});
    expect(imported.diagnostics).toEqual([]);
    const loaded = loadWorkbookRuntime(imported.document, {}, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      expect((await loaded.runtime.execute({kind: "filter.reapply", target: owner === "range" ? {kind: owner, sheetId: "sheet-1"} : {kind: owner, sheetId: "sheet-1", tableId: "xlsx-table-1-1"}})).status).toBe("unchanged");
      expect(loaded.runtime.snapshot().sheet("sheet-1").filteredRows).toEqual({3: true, 4: true});
      expect(loaded.runtime.snapshot().sheet("sheet-1").hiddenRows).toEqual({});
    } finally {loaded.runtime.dispose();}
  });
  it(`${owner} rejects a visible date literal outside groups with the full matcher`, async () => {
    const imported = await groupColumnFixture(owner, [
      {row: 1, col: 0, styleIndex: 1, value: {kind: "number", value: 45658}},
      {row: 2, col: 0, value: {kind: "number", value: 45366}},
      {row: 3, col: 0, styleIndex: 1, value: {kind: "number", value: 45366}},
      {row: 4, col: 0, value: {kind: "number", value: 999}},
    ], [4], ["45366"], [{grouping: "year", year: 2025}]);
    expect(filter(imported, owner).criteria).toEqual({});
    expect(filter(imported, owner).hiddenRows).toEqual({});
    expect(imported.document.sheets["sheet-1"].hiddenRows).toEqual({4: true});
    expect(imported.diagnostics).toHaveLength(1);
    expect(imported.diagnostics[0].message).toContain("date groups that disagree with the rows shown in the file (the file may be out of date)");
  });
  it.each([false, true])(`${owner} accepts already-grouped date overlap and a literal-only visible row, text=%s`, async text => {
    const imported = await groupColumnFixture(owner, [
      {row: 1, col: 0, styleIndex: 1, value: {kind: "number", value: 45366}},
      {row: 2, col: 0, value: text ? {kind: "string", value: "45366"} : {kind: "number", value: 45366}},
      {row: 3, col: 0, styleIndex: 1, value: {kind: "number", value: 45366}},
      {row: 4, col: 0, value: {kind: "number", value: 999}},
    ], [4], ["45366"], [{grouping: "month", year: 2024, month: 3}]);
    expect(imported.diagnostics).toEqual([]);
    expect(filter(imported, owner).criteria).toEqual({0: {type: "oneOf", values: [text ? "45366" : 45366], dateGroups: [{grouping: "month", year: 2024, month: 3}]}});
    expect(filter(imported, owner).hiddenRows).toEqual({4: true});
    expect(imported.document.sheets["sheet-1"].hiddenRows).toEqual({});
  });
  it.each(["1900", "1904"] as const)(`${owner} verifies cached formulas only in the 1900 epoch, source=%s`, async dateSystem => {
    const groups: XlsxCoreFilterDateGroupRecord[] = dateSystem === "1904" ? [{grouping: "day", year: 1904, month: 1, day: 1}] : [{grouping: "month", year: 1900, month: 1}];
    const imported = await groupColumnFixture(owner, [
      {row: 1, col: 0, styleIndex: 1, value: {kind: "number", value: 0.5}, formula: {kind: "ordinary", expression: "0.5"}},
      {row: 2, col: 0, styleIndex: 1, value: {kind: "number", value: 0.5}},
      {row: 3, col: 0, value: {kind: "number", value: 9}},
      {row: 4, col: 0, value: {kind: "number", value: 9}},
    ], [3, 4], [], groups, dateSystem);
    if (dateSystem === "1904") {
      expect(filter(imported, owner).criteria).toEqual({});
      expect(filter(imported, owner).hiddenRows).toEqual({});
      expect(imported.document.sheets["sheet-1"].hiddenRows).toEqual({3: true, 4: true});
      const losses = imported.diagnostics.filter(diagnostic => diagnostic.code === "tables-and-filters");
      expect(losses).toHaveLength(1);
      expect(losses[0].message).toContain("formulas whose results change in msheet's date system");
    } else {
      expect(imported.diagnostics).toEqual([]);
      expect(filter(imported, owner).criteria).toEqual({0: {type: "oneOf", values: [], dateGroups: [{grouping: "month", year: 1900, month: 1}]}});
      expect(filter(imported, owner).hiddenRows).toEqual({3: true, 4: true});
      expect(imported.document.sheets["sheet-1"].hiddenRows).toEqual({});
    }
  });
}
