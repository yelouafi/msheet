import {expect, it} from "vitest";
import {createOoxmlPackage, writeOoxmlArchive} from "@msheet/ooxml";
import {encodeXlsxCoreWorkbook, type XlsxCoreWorkbookRecord} from "@msheet/xlsx";
import {loadWorkbookRuntime, readSheetFilteredRows, type WorkbookCommand} from "@msheet/workbook-runtime";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {RuntimeWorkbookXlsxAdapter} from "../runtime-workbook-xlsx-adapter";
import {parseXlsxWorkbook, workbookXlsxAdapter} from "../index";
import {formulaResultFixture} from "./fixtures/formula-result-ooxml";
import {OFFICE_COLOR_THEME} from "@msheet/core/colors";

const cases = [
  ["dateGroup-only", '<filters><dateGroupItem year="2026" month="1" dateTimeGrouping="month"/></filters>', "date groups no cell matches"],
  ["dateGroup-mixed", '<filters><filter val="1234"/><dateGroupItem year="2026" dateTimeGrouping="year"/></filters>', "date groups no cell matches"],
  ["extraComparisons", '<customFilters><customFilter operator="greaterThan" val="0"/><customFilter operator="lessThan" val="2000"/><customFilter operator="notEqual" val="1000"/></customFilters>', "extra comparisons"],
  ["multipleCriteria", '<filters><filter val="1234"/></filters><customFilters><customFilter operator="greaterThan" val="0"/></customFilters>', "multiple criterion types"],
  ["dynamic", '<dynamicFilter type="aboveAverage"/>', "dynamic filters"],
  ["top10", '<top10 val="10"/>', "ranking filters"],
  ["icon", '<iconFilter iconSet="3Arrows" iconId="0"/>', "icon filters"],
  ["unmatchedValue", '<filters><filter val="1,234"/></filters>', "values that match no cell (e.g. formatted numbers such as 1,234)"],
  ["unmatchedEqual", '<customFilters><customFilter val="1,234"/></customFilters>', "values that match no cell (e.g. formatted numbers such as 1,234)"],
  ["unmatchedNotEqual", '<customFilters><customFilter operator="notEqual" val="1,234"/></customFilters>', "values that match no cell (e.g. formatted numbers such as 1,234)"],
  ["wildcard", '<customFilters><customFilter val="a?"/></customFilters>', "unsupported wildcards"],
  ["missingDxf", '<colorFilter dxfId="42"/>', "missing color styles"],
  ["nonFiniteThreshold", '<customFilters><customFilter operator="greaterThan" val="Infinity"/></customFilters>', "non-finite thresholds"],
  ["extension values", '<filters><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><mc:Choice Requires="x14"><x14:filter val="1234"/></mc:Choice><mc:Fallback/></mc:AlternateContent></filters>', "extensions"],
  ["extension icons", '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><mc:Choice Requires="x14"><x14:iconFilter iconSet="3Arrows" iconId="0"/></mc:Choice><mc:Fallback><customFilters><customFilter operator="greaterThan" val="0"/></customFilters></mc:Fallback></mc:AlternateContent>', "extensions"],
  ["partial extension values", '<filters><filter val="1234"/><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><mc:Choice Requires="x14"><x14:filter val="other"/></mc:Choice><mc:Fallback/></mc:AlternateContent></filters>', "extensions"],
  ["partly unmatched values", '<filters blank="1"><filter val="1234"/><filter val="absent"/></filters>', "values that match no cell (e.g. formatted numbers such as 1,234)"],
] as const;
type Owner = "range" | "table";
const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
const adapter = new RuntimeWorkbookXlsxAdapter(options);
const numericBody = (values: readonly number[], numberFormat: string, dateSystem: "1900" | "1904" = "1900") =>
  (source: XlsxCoreWorkbookRecord): XlsxCoreWorkbookRecord => ({...source, dateSystem, styles: [{}, {numberFormat}],
    sheets: source.sheets.map(sheet => ({...sheet, cells: sheet.cells.filter(cell => cell.col !== 3 && !(cell.col === 1 && cell.row > 0)).concat(
      values.map((value, index) => ({row: index + 1, col: 1, styleIndex: 1, value: {kind: "number" as const, value}}))),
    }))});

for (const owner of ["range", "table"] as const) {
  it.each([
    ["datetime body", [45366, 45366.5], "yyyy-mm-dd", "1900", '<customFilters><customFilter operator="greaterThan" val="45366"/></customFilters>', "unsupported comparisons"],
    ["datetime equality", [45366, 45366.5], "yyyy-mm-dd", "1900", '<customFilters><customFilter operator="equal" val="45366"/></customFilters>', "unsupported comparisons"],
    ["rounded list", [10, 10.4], "0", "1900", '<filters><filter val="10"/></filters>', "rounded numeric values"],
    ["float noise", [0.3, 0.30000000000000004], "0.0", "1900", '<filters><filter val="0.3"/></filters>', "rounded numeric values"],
    ["rounded equal", [10, 10.4], "0", "1900", '<customFilters><customFilter operator="equal" val="10"/></customFilters>', "rounded numeric values"],
    ["rounded notEqual", [10, 10.4], "0", "1900", '<customFilters><customFilter operator="notEqual" val="10"/></customFilters>', "rounded numeric values"],
  ] as const)(`${owner} rejects %s and leaves rows manual`, async (_name, values, format, dateSystem, xml, reason) => {
    const imported = await adapter.import(await fixture(owner, xml, true, false, false, numericBody(values, format, dateSystem)));
    const filter = owner === "range" ? imported.document.sheets["sheet-1"].filters?.default : imported.document.tables["xlsx-table-1-1"].filter;
    expect(filter?.criteria).toEqual({0: {type: "oneOf", values: ["Tea"]}});
    expect(filter?.hiddenRows).toEqual({});
    expect(imported.document.sheets["sheet-1"].hiddenRows).toEqual({1: true, 8: true});
    expect(readSheetFilteredRows(imported.document, "sheet-1")).toEqual({});
    expect(imported.diagnostics).toEqual([diagnostic(owner, reason, true)]);
  });

  it.each([
    ["integer dates", [45366, 45367], "yyyy-mm-dd", '<customFilters><customFilter operator="greaterThan" val="45366"/></customFilters>', {type: "dateAfter", value: 45366}, {1: true, 2: true, 3: true}],
    ["exact numeric list", [10, 11], "0", '<filters><filter val="10"/></filters>', {type: "oneOf", values: [10]}, {2: true, 3: true}],
    ["exact numeric equal", [10, 11], "0", '<customFilters><customFilter operator="equal" val="10"/></customFilters>', {type: "equals", value: 10}, {2: true, 3: true}],
    ["exact numeric notEqual", [10, 11], "0", '<customFilters><customFilter operator="notEqual" val="10"/></customFilters>', {type: "notEquals", value: 10}, {1: true, 2: true}],
  ] as const)(`${owner} represents %s control`, async (_name, values, format, xml, expected, filteredRows) => {
    const imported = await adapter.import(await fixture(owner, xml, true, false, false, numericBody(values, format)));
    const filter = owner === "range" ? imported.document.sheets["sheet-1"].filters?.default : imported.document.tables["xlsx-table-1-1"].filter;
    expect(filter?.criteria).toEqual({0: {type: "oneOf", values: ["Tea"]}, 1: expected});
    expect(filter?.hiddenRows).toEqual({1: true});
    expect(imported.document.sheets["sheet-1"].hiddenRows).toEqual({8: true});
    expect(imported.diagnostics).toEqual([]);
    const loaded = loadWorkbookRuntime(imported.document, options, () => {});
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      const target = owner === "range" ? {kind: owner, sheetId: "sheet-1"} : {kind: owner, sheetId: "sheet-1", tableId: "xlsx-table-1-1"};
      expect((await loaded.runtime.execute({kind: "filter.reapply", target})).status).toBe("committed");
      expect(loaded.runtime.snapshot().sheet("sheet-1").hiddenRows).toEqual({8: true});
      expect(loaded.runtime.snapshot().sheet("sheet-1").filteredRows).toEqual(filteredRows);
    } finally {loaded.runtime.dispose();}
  });

  it.each([false, true])(`${owner} checks CF-only colour loss with direct fill=%s`, async direct => {
    const imported = await adapter.import(await fixture(owner, '<colorFilter dxfId="0"/>', true, false, false, source => ({...source,
      differentialStyles: [{fillColor: "#ff0000"}], styles: [{}, {numberFormat: "#,##0", ...(direct ? {fillColor: "#ff0000"} : {})}],
      sheets: source.sheets.map(sheet => ({...sheet, cells: sheet.cells.filter(cell => cell.col !== 3), conditionalFormats: [{
        ranges: [{start: {row: 1, col: 1}, end: {row: 3, col: 1}}], priority: 1, stopIfTrue: false,
        differentialStyleIndex: 0, condition: {type: "formula", expression: "TRUE"},
      }]})),
    })));
    const filter = owner === "range" ? imported.document.sheets["sheet-1"].filters?.default : imported.document.tables["xlsx-table-1-1"].filter;
    expect(imported.document.sheets["sheet-1"].conditionalFormats).toHaveLength(1);
    expect(filter?.criteria).toEqual(direct ? {0: {type: "oneOf", values: ["Tea"]}, 1: {type: "color", target: "bgColor", color: "#ff0000"}} : {0: {type: "oneOf", values: ["Tea"]}});
    expect(filter?.hiddenRows).toEqual(direct ? {1: true} : {});
    expect(imported.document.sheets["sheet-1"].hiddenRows).toEqual(direct ? {8: true} : {1: true, 8: true});
    expect(readSheetFilteredRows(imported.document, "sheet-1")).toEqual(direct ? {1: true} : {});
    expect(imported.diagnostics).toEqual(direct ? [] : [diagnostic(owner, "colors that match no cell's own format", true)]);
  });
}

for (const owner of ["range", "table"] as const) {
  it.each([
    ["1904 date-time", "1904", "m/d/yy h:mm", [42000.25, 44000.5, 42001.75], "43000", true, 43462.25],
    ["1900 date-time", "1900", "m/d/yy h:mm", [42000.25, 44000.5, 42001.75], "43000", false, 42000.25],
    ["1904 time-only", "1904", "h:mm", [0.25, 0.75, 0.375], "0.5", false, 0.25],
  ] as const)(`${owner} handles %s numeric lessThan with the cell epoch`, async (_name, dateSystem, format, values, threshold, lossy, storedValue) => {
    const bytes = await fixture(owner, `<customFilters><customFilter operator="lessThan" val="${threshold}"/></customFilters>`, true, false, false, source => {
      const changed = numericBody(values, format, dateSystem)(source);
      return {...changed, sheets: changed.sheets.map(sheet => ({...sheet,
        rows: [{index: 2, hidden: true}, {index: 8, hidden: true}],
        cells: sheet.cells.map(cell => cell.col === 0 && cell.row > 0 ? {...cell, value: {kind: "string", value: "Tea"}} : cell),
      }))};
    });
    const imported = await adapter.import(bytes);
    const filter = owner === "range" ? imported.document.sheets["sheet-1"].filters?.default : imported.document.tables["xlsx-table-1-1"].filter;
    expect(filter?.criteria).toEqual(lossy ? {0: {type: "oneOf", values: ["Tea"]}}
      : {0: {type: "oneOf", values: ["Tea"]}, 1: {type: "lessThan", value: threshold === "0.5" ? 0.5 : 43000}});
    expect(filter?.hiddenRows).toEqual(lossy ? {} : {2: true});
    expect(imported.document.sheets["sheet-1"].hiddenRows).toEqual(lossy ? {2: true, 8: true} : {8: true});
    expect(readSheetFilteredRows(imported.document, "sheet-1")).toEqual(lossy ? {} : {2: true});
    expect(imported.diagnostics).toEqual(lossy ? [diagnostic(owner, "unsupported comparisons", true)] : []);
    const loaded = loadWorkbookRuntime(imported.document, options, () => {});
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      expect(loaded.runtime.snapshot().cell("sheet-1", {row: 1, col: 1})?.value).toEqual({kind: "number", value: storedValue});
      const target = owner === "range" ? {kind: owner, sheetId: "sheet-1"} : {kind: owner, sheetId: "sheet-1", tableId: "xlsx-table-1-1"};
      expect((await loaded.runtime.execute({kind: "filter.reapply", target})).status).toBe(lossy ? "committed" : "unchanged");
      expect(loaded.runtime.snapshot().sheet("sheet-1").hiddenRows).toEqual({8: true});
      expect(loaded.runtime.snapshot().sheet("sheet-1").filteredRows).toEqual(lossy ? {} : {2: true});
    } finally {loaded.runtime.dispose();}
  });

  it.each([
    ["values list", '<filters><filter val="10"/></filters>', [3], {3: true, 8: true}],
    ["numeric equal", '<customFilters><customFilter operator="equal" val="10"/></customFilters>', [3], {3: true, 8: true}],
    ["numeric notEqual", '<customFilters><customFilter operator="notEqual" val="10"/></customFilters>', [1, 2], {1: true, 2: true, 8: true}],
  ] as const)(`${owner} drops %s with a literal match and an uncached rounded formula`, async (_name, xml, hidden, expectedHiddenRows) => {
    const bytes = await fixture(owner, xml, true, false, false, source => {
      const changed = numericBody([10, 11, 12], "0")(source);
      return {...changed, sheets: changed.sheets.map(sheet => ({...sheet,
        rows: [...hidden, 8].map(index => ({index, hidden: true})),
        cells: sheet.cells.map(cell => cell.col === 1 && cell.row === 2
          ? {row: 2, col: 1, styleIndex: 1, formula: {kind: "ordinary", expression: "10.4"}}
          : cell.col === 0 && cell.row > 0 ? {...cell, value: {kind: "string", value: "Tea"}} : cell),
      }))};
    });
    const decoded = await parseXlsxWorkbook(bytes);
    expect(decoded.document.sheets["sheet-1"].cells["2,1"].value).toBe(null);
    const imported = await adapter.import(bytes);
    const filter = owner === "range" ? imported.document.sheets["sheet-1"].filters?.default : imported.document.tables["xlsx-table-1-1"].filter;
    expect(filter?.criteria).toEqual({0: {type: "oneOf", values: ["Tea"]}});
    expect(filter?.hiddenRows).toEqual({});
    expect(imported.document.sheets["sheet-1"].hiddenRows).toEqual(expectedHiddenRows);
    expect(readSheetFilteredRows(imported.document, "sheet-1")).toEqual({});
    expect(imported.diagnostics).toEqual([diagnostic(owner, "values msheet could not check (formulas without cached results)", true)]);
    const loaded = loadWorkbookRuntime(imported.document, options, () => {});
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      expect(loaded.runtime.snapshot().cell("sheet-1", {row: 2, col: 1})?.value).toEqual({kind: "number", value: 10.4});
      const target = owner === "range" ? {kind: owner, sheetId: "sheet-1"} : {kind: owner, sheetId: "sheet-1", tableId: "xlsx-table-1-1"};
      expect((await loaded.runtime.execute({kind: "filter.reapply", target})).status).toBe("committed");
      expect(loaded.runtime.snapshot().sheet("sheet-1").hiddenRows).toEqual({8: true});
      expect(loaded.runtime.snapshot().sheet("sheet-1").filteredRows).toEqual({});
    } finally {loaded.runtime.dispose();}
  });
}

it("drops an uncached formatted numeric formula whose only possible match is unverified", async () => {
  const imported = await adapter.import(await fixture("range", '<filters><filter val="1,234"/></filters>', true, false, false, source => ({...source,
    sheets: source.sheets.map(sheet => ({...sheet, cells: sheet.cells.filter(cell => cell.col !== 3).map(cell => cell.col === 1 && cell.row > 0
      ? {row: cell.row, col: 1, styleIndex: 1, formula: {kind: "ordinary", expression: "1.234*1000"}} : cell)})),
  })));
  expect(imported.document.sheets["sheet-1"].filters?.default.criteria).toEqual({0: {type: "oneOf", values: ["Tea"]}});
  expect(imported.document.sheets["sheet-1"].filters?.default.hiddenRows).toEqual({});
  expect(imported.document.sheets["sheet-1"].hiddenRows).toEqual({1: true, 8: true});
  expect(readSheetFilteredRows(imported.document, "sheet-1")).toEqual({});
  expect(imported.diagnostics).toEqual([diagnostic("range", "values msheet could not check (formulas without cached results)", true)]);
});

it("checks numeric rounding even when raw text matches a text cell", async () => {
  const imported = await adapter.import(await fixture("range", '<filters><filter val="10"/></filters>', true, false, false, source => {
    const changed = numericBody([10, 10.4], "0")(source);
    return {...changed, sheets: changed.sheets.map(sheet => ({...sheet, cells: sheet.cells.map(cell => cell.col === 1 && cell.row === 1
      ? {...cell, value: {kind: "string", value: "10"}} : cell)}))};
  }));
  expect(imported.document.sheets["sheet-1"].filters?.default.criteria).toEqual({0: {type: "oneOf", values: ["Tea"]}});
  expect(imported.document.sheets["sheet-1"].filters?.default.hiddenRows).toEqual({});
  expect(imported.document.sheets["sheet-1"].hiddenRows).toEqual({1: true, 8: true});
  expect(readSheetFilteredRows(imported.document, "sheet-1")).toEqual({});
  expect(imported.diagnostics).toEqual([diagnostic("range", "rounded numeric values", true)]);
});

it("verifies a cell's own theme-linked fill against the source palette", async () => {
  const imported = await adapter.import(await fixture("range", '<colorFilter dxfId="0"/>', true, false, false, source => ({...source,
    colorTheme: {colors: {...OFFICE_COLOR_THEME.colors, accent1: "#ff0000"}},
    differentialStyles: [{fillColor: "#ff0000"}], styles: [{}, {fillColor: {kind: "theme", slot: "accent1"}}],
    sheets: source.sheets.map(sheet => ({...sheet, cells: sheet.cells.filter(cell => cell.col !== 3)})),
  })));
  expect(imported.document.sheets["sheet-1"].filters?.default.criteria).toEqual({0: {type: "oneOf", values: ["Tea"]}, 1: {type: "color", target: "bgColor", color: "#ff0000"}});
  expect(imported.document.sheets["sheet-1"].filters?.default.hiddenRows).toEqual({1: true});
  expect(imported.document.sheets["sheet-1"].hiddenRows).toEqual({8: true});
  expect(imported.diagnostics).toEqual([]);
});
async function fixture(owner: Owner, xml: string, represented = true, emptyTable = false, activeOther = false,
  change?: (source: XlsxCoreWorkbookRecord) => XlsxCoreWorkbookRecord) {
  const range = {start: {row: 0, col: 0}, end: {row: 3, col: 1}};
  const source: XlsxCoreWorkbookRecord = {dateSystem: "1900", calculationMode: "automatic", fullCalculationOnLoad: false,
    styles: [{}, {numberFormat: "#,##0"}], sheets: [{name: "Generated", visibility: "visible", showGridlines: true,
      frozenRows: 0, frozenColumns: 0, columns: [], merges: [], rows: [{index: 1, hidden: true}, {index: 8, hidden: true}],
      cells: [{row: 0, col: 0, value: {kind: "string", value: "Drink"}}, {row: 0, col: 1, value: {kind: "string", value: "Amount"}},
        {row: 1, col: 0, value: {kind: "string", value: "Tea"}}, {row: 2, col: 0, value: {kind: "string", value: "Coffee"}},
        {row: 3, col: 0, value: {kind: "string", value: "Tea"}},
        ...[1, 2, 3].map(row => ({row, col: 1, styleIndex: 1, value: {kind: "number" as const, value: 1234}})),
        {row: 0, col: 3, formula: {kind: "dynamic-array", reference: "D1", expression: "SUBTOTAL(9,B2:B4)"}, value: {kind: "number", value: represented || activeOther ? 2468 : 3702}}],
      ...(owner === "range" ? {autoFilter: {range, columns: []}} : {}),
      tables: owner === "table" || emptyTable || activeOther ? [{id: 1, name: "GeneratedTable", range: emptyTable || activeOther ? {start: {row: 0, col: 5}, end: {row: emptyTable ? 0 : 3, col: 5}} : range,
        hasHeaders: true, showTotals: false, showFilterButtons: true,
        columns: emptyTable || activeOther ? [{id: 1, name: "Empty"}] : [{id: 1, name: "Drink"}, {id: 2, name: "Amount"}],
        style: {firstColumn: false, lastColumn: false, bandedRows: false, bandedColumns: false},
        autoFilter: emptyTable || activeOther ? {range: {start: {row: 0, col: 5}, end: {row: emptyTable ? 0 : 3, col: 5}}, columns: [{col: 5, criterion: {kind: "custom", join: "and", criteria: [{operator: "greaterThan", value: "0"}]}}]} : {range, columns: []}}] : [],
    }]};
  const archive = encodeXlsxCoreWorkbook(change ? change(source) : source), parts = new Map(archive.parts);
  const path = owner === "range" ? "xl/worksheets/sheet1.xml" : "xl/tables/table1.xml";
  const original = new TextDecoder().decode(parts.get(path));
  const filter = `<autoFilter ref="A1:B4">${represented ? '<filterColumn colId="0"><filters><filter val="Tea"/></filters></filterColumn>' : ""}<filterColumn colId="1">${xml}</filterColumn></autoFilter>`;
  const changed = original.replace(/<autoFilter\b[^>]*(?:\/>|>[\s\S]*?<\/autoFilter>)/, filter);
  expect(changed).not.toBe(original);
  parts.set(path, new TextEncoder().encode(changed));
  return writeOoxmlArchive(createOoxmlPackage(parts));
}

it("table matching excludes the totals row even when the raw filter ref includes it", async () => {
  const imported = await adapter.import(await fixture("table", '<filters><filter val="30"/></filters>', true, false, false, source => ({
    ...source, sheets: source.sheets.map(sheet => ({...sheet,
      cells: sheet.cells.filter(cell => cell.col !== 3).map(cell => cell.col === 1 && cell.row > 0
        ? {...cell, value: {kind: "number", value: cell.row === 1 ? 10 : cell.row === 2 ? 20 : 30}} : cell),
      tables: sheet.tables?.map(table => ({...table, showTotals: true,
        autoFilter: {range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, columns: []}})),
    })),
  })));
  expect(Object.keys(imported.document.tables)).toEqual(["xlsx-table-1-1"]);
  expect(imported.document.tables["xlsx-table-1-1"].filter?.criteria).toEqual({0: {type: "oneOf", values: ["Tea"]}});
  expect(imported.document.tables["xlsx-table-1-1"].filter?.hiddenRows).toEqual({});
  expect(imported.document.sheets["sheet-1"].hiddenRows).toEqual({1: true, 8: true});
  expect(readSheetFilteredRows(imported.document, "sheet-1")).toEqual({});
  expect(imported.diagnostics).toEqual([
    {severity: "warning", code: "tables-and-filters", sheetName: "Generated", message: "A table filter range that differs from its table bounds was normalized."},
    diagnostic("table", "values that match no cell (e.g. formatted numbers such as 1,234)", true),
  ]);
});

it.each([
  ["1900", "lessThan", "1", {type: "dateBefore", value: 1}],
  ["1904", "lessThan", "1", {type: "dateBefore", value: 1463}],
  ["1900", "equal", "0", {type: "dateEquals", value: 0}],
  ["1904", "equal", "0", {type: "dateEquals", value: 1462}],
] as const)("normalizes custom date thresholds from the %s epoch (%s) before Reapply", async (dateSystem, operator, threshold, expected) => {
  const bytes = await formulaResultFixture([{name: "Dates", cells: '<row r="1"><c r="A1" t="inlineStr"><is><t>Date</t></is></c></row><row r="2"><c r="A2" s="1"><v>0</v></c></row><row r="3" hidden="1"><c r="A3" s="1"><v>2</v></c></row>',
    afterSheetData: `<autoFilter ref="A1:A3"><filterColumn colId="0"><customFilters><customFilter operator="${operator}" val="${threshold}"/></customFilters></filterColumn></autoFilter>`}], {date1904: dateSystem === "1904"});
  const imported = await adapter.import(bytes);
  expect(imported.diagnostics).toEqual([]);
  expect(imported.document.sheets["sheet-1"].filters?.default.criteria).toEqual({0: expected});
  expect(imported.document.sheets["sheet-1"].filters?.default.hiddenRows).toEqual({2: true});
  const loaded = loadWorkbookRuntime(imported.document, options, () => {});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  try {
    expect((await loaded.runtime.execute({kind: "filter.reapply", target: {kind: "range", sheetId: "sheet-1"}})).status).toBe("unchanged");
    expect(loaded.runtime.snapshot().sheet("sheet-1").hiddenRows).toEqual({});
    expect(loaded.runtime.snapshot().sheet("sheet-1").filteredRows).toEqual({2: true});
    expect(loaded.runtime.snapshot().cell("sheet-1", {row: 1, col: 0})?.value).toEqual({kind: "number", value: dateSystem === "1904" ? 1462 : 0});
  } finally {loaded.runtime.dispose();}
});

it.each([false, true])("verifies a formula-only value match with cache=%s without calculating in the codec", async cached => {
  const bytes = await formulaResultFixture([{name: "Generated", cells: `<row r="1"><c r="A1" t="inlineStr"><is><t>Drink</t></is></c></row><row r="2"><c r="A2" t="str"><f>"Tea"</f>${cached ? '<v>Tea</v>' : ""}</c></row><row r="3" hidden="1"><c r="A3" t="inlineStr"><is><t>Coffee</t></is></c></row>`,
    afterSheetData: '<autoFilter ref="A1:A3"><filterColumn colId="0"><filters><filter val="Tea"/></filters></filterColumn></autoFilter>'}]);
  const decoded = await parseXlsxWorkbook(bytes);
  expect(decoded.document.sheets["sheet-1"].cells["1,0"].value).toBe(cached ? "Tea" : null);
  expect(decoded.document.sheets["sheet-1"].filters?.criteria).toEqual(cached ? {0: {type: "oneOf", values: ["Tea"]}} : {});
  expect(decoded.warnings).toEqual([]);
  const imported = await adapter.import(bytes);
  expect(imported.diagnostics).toEqual(cached ? [] : [{severity: "warning", code: "tables-and-filters", sheetName: "Generated",
    message: 'Filter on Generated!A1:A3 uses criteria msheet cannot represent (column A: values msheet could not check (formulas without cached results)). Rows Excel hid stay hidden, but msheet will not re-evaluate those criteria. Changing or removing this filter unhides them. SUBTOTAL counts manually hidden rows because the sheet is not in filter mode.'}]);
  expect(imported.document.sheets["sheet-1"].filters?.default.criteria).toEqual(cached ? {0: {type: "oneOf", values: ["Tea"]}} : {});
  expect(imported.document.sheets["sheet-1"].filters?.default.hiddenRows).toEqual(cached ? {2: true} : {});
  expect(imported.document.sheets["sheet-1"].hiddenRows).toEqual(cached ? {} : {2: true});
  const loaded = loadWorkbookRuntime(imported.document, options, () => {});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  try {
    expect((await loaded.runtime.execute({kind: "filter.reapply", target: {kind: "range", sheetId: "sheet-1"}})).status).toBe(cached ? "unchanged" : "rejected");
    expect(loaded.runtime.snapshot().sheet("sheet-1").hiddenRows).toEqual(cached ? {} : {2: true});
    expect(loaded.runtime.snapshot().sheet("sheet-1").filteredRows).toEqual(cached ? {2: true} : {});
    expect(loaded.runtime.snapshot().cell("sheet-1", {row: 1, col: 0})?.value).toBe("Tea");
  } finally {loaded.runtime.dispose();}
});

it.each(["1.5", "9007199254740992"])("drops date threshold %s that date comparisons cannot faithfully represent", async threshold => {
  const imported = await adapter.import(await fixture("range", `<customFilters><customFilter operator="lessThan" val="${threshold}"/></customFilters>`, true, false, false,
    source => ({...source, dateSystem: "1904", styles: [{}, {numberFormat: "yyyy-mm-dd"}],
      sheets: source.sheets.map(sheet => ({...sheet, cells: sheet.cells.filter(cell => cell.col !== 3)}))})));
  expect(imported.document.sheets["sheet-1"].filters?.default.criteria).toEqual({0: {type: "oneOf", values: ["Tea"]}});
  expect(imported.document.sheets["sheet-1"].filters?.default.hiddenRows).toEqual({});
  expect(imported.document.sheets["sheet-1"].hiddenRows).toEqual({1: true, 8: true});
  expect(readSheetFilteredRows(imported.document, "sheet-1")).toEqual({});
  expect(imported.diagnostics).toEqual([diagnostic("range", "unsupported comparisons", true)]);
});

it("matches boolean-looking text case-insensitively before boolean inference", async () => {
  const bytes = await formulaResultFixture([{name: "Generated", cells: '<row r="1"><c r="A1" t="inlineStr"><is><t>Text</t></is></c></row><row r="2"><c r="A2" t="inlineStr"><is><t>TRUE</t></is></c></row><row r="3" hidden="1"><c r="A3" t="inlineStr"><is><t>No</t></is></c></row>',
    afterSheetData: '<autoFilter ref="A1:A3"><filterColumn colId="0"><filters><filter val="True"/></filters></filterColumn></autoFilter>'}]);
  const imported = await adapter.import(bytes);
  expect(imported.diagnostics).toEqual([]);
  expect(imported.document.sheets["sheet-1"].filters?.default.criteria).toEqual({0: {type: "oneOf", values: ["TRUE"]}});
  const loaded = loadWorkbookRuntime(imported.document, options, () => {});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  try {
    expect((await loaded.runtime.execute({kind: "filter.reapply", target: {kind: "range", sheetId: "sheet-1"}})).status).toBe("unchanged");
    expect(loaded.runtime.snapshot().sheet("sheet-1").hiddenRows).toEqual({});
    expect(loaded.runtime.snapshot().sheet("sheet-1").filteredRows).toEqual({2: true});
  } finally {loaded.runtime.dispose();}
});

it("the public bridge adapter reports dynamic-filter loss exactly once", async () => {
  const bytes = await fixture("range", '<dynamicFilter type="aboveAverage"/>');
  const imported = await workbookXlsxAdapter.import(bytes);
  expect(imported.document.sheets["sheet-1"].filters?.criteria).toEqual({0: {type: "oneOf", values: ["Tea"]}});
  expect(imported.diagnostics).toEqual([diagnostic("range", "dynamic filters", true)]);
  expect((await adapter.import(bytes)).diagnostics).toEqual([diagnostic("range", "dynamic filters", true)]);
});

it("names both lossy columns and uses only the affected sheet's filter mode", async () => {
  const imported = await adapter.import(await formulaResultFixture([
    {name: "Generated", cells: '<row r="1"/><row r="2" hidden="1"/>', afterSheetData: '<autoFilter ref="A1:B4"><filterColumn colId="1"><top10 val="10"/></filterColumn><filterColumn colId="0"><dynamicFilter type="aboveAverage"/></filterColumn></autoFilter>'},
    {name: "Active", cells: '<row r="1"/><row r="2"><c r="A2" t="inlineStr"><is><t>Tea</t></is></c></row>', afterSheetData: '<autoFilter ref="A1:A2"><filterColumn colId="0"><filters><filter val="Tea"/></filters></filterColumn></autoFilter>'},
  ]));
  expect(imported.document.sheetOrder).toEqual(["sheet-1", "sheet-2"]);
  expect(imported.document.sheets["sheet-1"].filters?.default.criteria).toEqual({});
  expect(imported.document.sheets["sheet-1"].hiddenRows).toEqual({1: true});
  expect(readSheetFilteredRows(imported.document, "sheet-1")).toEqual({});
  expect(imported.document.sheets["sheet-2"].filters?.default.criteria).toEqual({0: {type: "oneOf", values: ["Tea"]}});
  expect(imported.diagnostics).toEqual([{severity: "warning", code: "tables-and-filters", sheetName: "Generated",
    message: 'Filter on Generated!A1:B4 uses criteria msheet cannot represent (column A: dynamic filters; column B: ranking filters). Rows Excel hid stay hidden, but msheet will not re-evaluate those criteria. Changing or removing this filter unhides them. SUBTOTAL counts manually hidden rows because the sheet is not in filter mode.'}]);
});
function diagnostic(owner: Owner, reason: string, represented: boolean, filterMode = represented) {
  return {severity: "warning", code: "tables-and-filters", sheetName: "Generated",
    message: `Filter on Generated!A1:B4${owner === "table" ? ' (table "GeneratedTable")' : ""} uses criteria msheet cannot represent (column B: ${reason}). Rows Excel hid stay hidden, but msheet will not re-evaluate those criteria. ${represented ? "Reapplying, changing or removing this filter unhides them; only the remaining criteria are then evaluated." : owner === "table" ? "Changing this filter or unhiding the rows shows them." : "Changing or removing this filter unhides them."}${filterMode ? "" : " SUBTOTAL counts manually hidden rows because the sheet is not in filter mode."}`};
}
for (const owner of ["range", "table"] as const) for (const represented of [true, false]) {
  it.each(cases)(`${owner} represented=${represented}: %s drops the whole column and preserves fallback through reload and XLSX`, async (_kind, xml, reason) => {
    const imported = await adapter.import(await fixture(owner, xml, represented));
    const document = imported.document, sheetId = "sheet-1";
    const filter = owner === "range" ? document.sheets[sheetId].filters?.default : document.tables["xlsx-table-1-1"].filter;
    expect(filter?.criteria ?? {}).toEqual(represented ? {0: {type: "oneOf", values: ["Tea"]}} : {});
    expect(filter?.hiddenRows ?? {}).toEqual({});
    expect(document.sheets[sheetId].hiddenRows).toEqual({1: true, 8: true});
    expect(readSheetFilteredRows(document, sheetId)).toEqual({});
    expect(imported.diagnostics).toEqual([diagnostic(owner, reason, represented)]);
    if (represented) {
      const loaded = loadWorkbookRuntime(document, options, () => {});
      if (loaded.status !== "loaded") throw Error(loaded.message);
      try {
        const target = owner === "range" ? {kind: owner, sheetId} : {kind: owner, sheetId, tableId: "xlsx-table-1-1"};
        expect((await loaded.runtime.execute({kind: "filter.reapply", target})).status).toBe("committed");
        expect(loaded.runtime.snapshot().sheet(sheetId).hiddenRows).toEqual({8: true});
        expect(loaded.runtime.snapshot().sheet(sheetId).filteredRows).toEqual({2: true});
      } finally {loaded.runtime.dispose();}
    }
    const loaded = loadWorkbookRuntime(document, options, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      expect(loaded.runtime.snapshot().document()).toEqual(document);
      expect(loaded.runtime.snapshot().cell(sheetId, {row: 0, col: 3})?.value).toEqual({kind: "number", value: represented ? 2468 : 3702});
    } finally {loaded.runtime.dispose();}
    const exported = await adapter.export(document);
    expect(exported.diagnostics).toEqual([]);
    const again = await adapter.import(exported.bytes);
    expect(again.diagnostics).toEqual([]);
    // The remaining represented owner takes the single hidden bit on reimport.
    expect(again.document.sheets[sheetId].hiddenRows).toEqual(represented ? {8: true} : {1: true, 8: true});
    expect(readSheetFilteredRows(again.document, sheetId)).toEqual(represented ? {1: true} : {});
    const againFilter = owner === "range" ? again.document.sheets[sheetId].filters?.default : again.document.tables["xlsx-table-1-1"].filter;
    expect(againFilter?.criteria ?? {}).toEqual(represented ? {0: {type: "oneOf", values: ["Tea"]}} : {});
    expect(againFilter?.hiddenRows ?? {}).toEqual(represented ? {1: true} : {});
  });
}
it.each(["range", "table"] as const)("%s dateGroup-only reapply/set/remove evaluate only represented criteria", async owner => {
  const imported = await adapter.import(await fixture(owner, cases[0][1]));
  const target = owner === "range" ? {kind: owner, sheetId: "sheet-1"} : {kind: owner, sheetId: "sheet-1", tableId: "xlsx-table-1-1"};
  const commands: WorkbookCommand[] = [{kind: "filter.reapply", target}, {kind: "filter.set", target, criteria: {0: {type: "oneOf", values: ["Tea"]}}},
    {kind: "filter.set", target, criteria: {0: {type: "oneOf", values: ["Coffee"]}}}, {kind: "filter.remove", target}];
  for (const [index, command] of commands.entries()) {
    const loaded = loadWorkbookRuntime(imported.document, options, () => {});
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      expect((await loaded.runtime.execute(command)).status).toBe("committed");
      expect(loaded.runtime.snapshot().sheet("sheet-1").hiddenRows).toEqual({8: true});
      expect(loaded.runtime.snapshot().sheet("sheet-1").filteredRows).toEqual(index === 3 ? {} : index === 2 ? {1: true, 3: true} : {2: true});
    } finally {loaded.runtime.dispose();}
  }
});
it("uses prepared filter mode when the only represented table has an empty body", async () => {
  const imported = await adapter.import(await fixture("range", cases[0][1], false, true));
  expect(Object.keys(imported.document.tables)).toEqual(["xlsx-table-1-1"]);
  expect(imported.document.tables["xlsx-table-1-1"].filter?.criteria).toEqual({5: {type: "greaterThan", value: 0}});
  expect(imported.diagnostics).toEqual([diagnostic("range", "date groups no cell matches", false)]);
});
it.each(["range", "table"] as const)("zero-criteria %s removal preserves its defined fallback behavior and rejects Reapply", async owner => {
  const imported = await adapter.import(await fixture(owner, cases[0][1], false));
  expect(imported.diagnostics).toEqual([diagnostic(owner, "date groups no cell matches", false)]);
  const loaded = loadWorkbookRuntime(imported.document, options, () => {});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  try {
    const target = owner === "range" ? {kind: owner, sheetId: "sheet-1"} : {kind: owner, sheetId: "sheet-1", tableId: "xlsx-table-1-1"};
    expect((await loaded.runtime.execute({kind: "filter.reapply", target})).status).toBe("rejected");
    expect(loaded.runtime.snapshot().sheet("sheet-1").hiddenRows).toEqual({1: true, 8: true});
    expect((await loaded.runtime.execute({kind: "filter.remove", target})).status).toBe(owner === "range" ? "committed" : "unchanged");
    expect(loaded.runtime.snapshot().sheet("sheet-1").hiddenRows).toEqual(owner === "range" ? {8: true} : {1: true, 8: true});
    expect(loaded.runtime.snapshot().sheet("sheet-1").filteredRows).toEqual({});
    if (owner === "table") expect((await loaded.runtime.execute({kind: "sheet.setAxisVisibility", sheetId: "sheet-1", axis: "row", writes: [{index: 1, hidden: false}]})).status).toBe("committed");
    expect(loaded.runtime.snapshot().sheet("sheet-1").hiddenRows).toEqual({8: true});
  } finally {loaded.runtime.dispose();}
});

it("omits the SUBTOTAL clause for a lossy-only region when another table enables sheet filter mode", async () => {
  const imported = await adapter.import(await fixture("range", cases[0][1], false, false, true));
  expect(imported.document.sheets["sheet-1"].filters?.default.criteria).toEqual({});
  expect(imported.document.tables["xlsx-table-1-1"].filter?.criteria).toEqual({5: {type: "greaterThan", value: 0}});
  expect(imported.diagnostics).toEqual([diagnostic("range", "date groups no cell matches", false, true)]);
});
it.each(["range", "table"] as const)("%s applying represented criteria after losing every column clears fallback", async owner => {
  const imported = await adapter.import(await fixture(owner, cases[0][1], false));
  const loaded = loadWorkbookRuntime(imported.document, options, () => {});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  try {
    const target = owner === "range" ? {kind: owner, sheetId: "sheet-1"} : {kind: owner, sheetId: "sheet-1", tableId: "xlsx-table-1-1"};
    expect((await loaded.runtime.execute({kind: "filter.set", target, criteria: {0: {type: "oneOf", values: ["Tea"]}}})).status).toBe("committed");
    expect(loaded.runtime.snapshot().sheet("sheet-1").hiddenRows).toEqual({8: true});
    expect(loaded.runtime.snapshot().sheet("sheet-1").filteredRows).toEqual({2: true});
  } finally {loaded.runtime.dispose();}
});
// Generated val="1234" on #,##0 cells checks clean mapping, not Excel display-text parity.
for (const owner of ["range", "table"] as const) {
  it.each([
    ['<filters blank="1"/>', {type: "oneOf", values: [], includeBlank: true}],
    ['<filters><filter val="1234"/></filters>', {type: "oneOf", values: [1234]}],
    ['<filters><filter val="1234.0"/></filters>', {type: "oneOf", values: [1234]}],
    ['<customFilters><customFilter val="1234"/></customFilters>', {type: "equals", value: 1234}],
    ['<customFilters><customFilter operator="notEqual" val="1234"/></customFilters>', {type: "notEquals", value: 1234}],
  ])(`${owner} keeps clean criteria represented: %s`, async (xml, expected) => {
    const imported = await adapter.import(await fixture(owner, xml as string));
    const filter = owner === "range" ? imported.document.sheets["sheet-1"].filters?.default : imported.document.tables["xlsx-table-1-1"].filter;
    expect(filter?.criteria).toEqual({0: {type: "oneOf", values: ["Tea"]}, 1: expected});
    expect(filter?.hiddenRows).toEqual({1: true});
    expect(imported.document.sheets["sheet-1"].hiddenRows).toEqual({8: true});
    expect(imported.diagnostics).toEqual([]);
  });
}

it("table date groups cannot verify a match using only its totals row", async () => {
  const imported = await adapter.import(await fixture("table", '<filters><dateGroupItem year="2024" month="3" dateTimeGrouping="month"/></filters>', true, false, false, source => {
    const dates = numericBody([45397, 45398, 45366], "m/d/yy")(source);
    return {...dates, sheets: dates.sheets.map(sheet => ({...sheet,
      tables: sheet.tables?.map(table => ({...table, showTotals: true,
        autoFilter: {range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, columns: []}})),
    }))};
  }));
  expect(Object.keys(imported.document.tables)).toEqual(["xlsx-table-1-1"]);
  expect(imported.document.tables["xlsx-table-1-1"].filter?.criteria).toEqual({0: {type: "oneOf", values: ["Tea"]}});
  expect(imported.document.tables["xlsx-table-1-1"].filter?.hiddenRows).toEqual({});
  expect(imported.document.sheets["sheet-1"].hiddenRows).toEqual({1: true, 8: true});
  expect(imported.diagnostics).toEqual([
    {severity: "warning", code: "tables-and-filters", sheetName: "Generated", message: "A table filter range that differs from its table bounds was normalized."},
    diagnostic("table", "date groups no cell matches", true),
  ]);
});
