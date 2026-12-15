import {expect, it} from "vitest";
import {createOoxmlPackage, readOoxmlArchive, writeOoxmlArchive} from "@msheet/ooxml";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "@msheet/workbook-runtime";
import {encodeXlsxCoreWorkbook, type XlsxCoreWorkbookRecord} from "@msheet/xlsx";
import {RuntimeWorkbookXlsxAdapter} from "../runtime";

it.each(["range", "table"] as const)("round-trips groups-only and values blank groups in XLSX %s filters", async kind => {
  const runtime = createWorkbookRuntime({rows: 8, cols: 3}, () => {}), sheetId = "sheet-1";
  const commit = async (command: WorkbookCommand) => expect(await runtime.execute(command)).toMatchObject({status: "committed"});
  try {
    await commit({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "Keep"}, {row: 0, col: 1, input: "Groups"}, {row: 0, col: 2, input: "Mixed"},
      {row: 1, col: 0, input: "yes"}, {row: 1, col: 1, input: "45366"}, {row: 1, col: 2, input: "45366"},
      {row: 2, col: 0, input: "yes"}, {row: 2, col: 1, input: "45397"}, {row: 2, col: 2, input: "literal"},
      {row: 3, col: 0, input: "yes"}, {row: 3, col: 1, input: "45366"},
    ]});
    const range = {start: {row: 0, col: 0}, end: {row: 3, col: 2}};
    await commit({kind: "cells.formatRanges", sheetId, ranges: [range], format: {displayFormat: "m/d/yyyy"}});
    if (kind === "table") await commit({kind: "table.create", sheetId, ...range});
    await commit({kind: "filter.set", target: kind === "range" ? {kind, sheetId} : {kind, sheetId, tableId: "table-1"},
      ...(kind === "range" ? {range} : {}), criteria: {
        0: {type: "equals", value: "yes"},
        1: {type: "oneOf", values: [], dateGroups: [{grouping: "month", year: 2024, month: 3}]},
        2: {type: "oneOf", values: ["literal"], includeBlank: true, dateGroups: [{grouping: "month", year: 2024, month: 3}]},
      }});
    expect(runtime.snapshot().sheet(sheetId).filteredRows).toEqual({2: true});
    const adapter = new RuntimeWorkbookXlsxAdapter(), exported = await adapter.export(runtime.snapshot().document());
    const archive = await readOoxmlArchive(exported.bytes);
    const xml = new TextDecoder().decode(archive.parts.get(kind === "range" ? "xl/worksheets/sheet1.xml" : "xl/tables/table1.xml"));
    expect(xml.match(/<filterColumn\b/g)).toHaveLength(3);
    expect(xml.match(/<dateGroupItem\b/g)).toHaveLength(2);
    expect(xml).toContain('blank="1"');
    expect(xml.indexOf('<filter val="literal"')).toBeLessThan(xml.lastIndexOf('<dateGroupItem'));
    expect(exported.diagnostics).toEqual([]);
    const imported = await adapter.import(exported.bytes);
    expect(imported.diagnostics).toEqual([]);
    expect(Object.keys(imported.document.tables)).toEqual(kind === "table" ? ["xlsx-table-1-1"] : []);
    const filter = kind === "range" ? imported.document.sheets[sheetId].filters?.default : Object.values(imported.document.tables)[0].filter;
    expect(filter?.criteria).toEqual({
      0: {type: "equals", value: "yes"},
      1: {type: "oneOf", values: [], dateGroups: [{grouping: "month", year: 2024, month: 3}]},
      2: {type: "oneOf", values: ["literal"], includeBlank: true, dateGroups: [{grouping: "month", year: 2024, month: 3}]},
    });
    const loaded = loadWorkbookRuntime(imported.document, {}, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      expect(loaded.runtime.snapshot().sheet(sheetId).filteredRows).toEqual({2: true});
      expect(loaded.runtime.snapshot().sheet(sheetId).hiddenRows).toEqual({});
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});


it.each(["range", "table"] as const)("imported values-plus-groups preserve criteria and Reapply visibility across a %s round trip", async kind => {
  const range = {start: {row: 0, col: 0}, end: {row: 3, col: 0}};
  const autoFilter = {range, columns: [{col: 0, criterion: {kind: "values" as const, values: ["45366"],
    includeBlank: false, dateGroups: [{grouping: "year" as const, year: 2025}]}}]};
  const source: XlsxCoreWorkbookRecord = {dateSystem: "1900", calculationMode: "automatic", fullCalculationOnLoad: false,
    styles: [{}, {numberFormat: "m/d/yy"}], sheets: [{name: "Generated", visibility: "visible", showGridlines: true,
      frozenRows: 0, frozenColumns: 0, rows: [{index: 1, hidden: true}], columns: [], merges: [], cells: [
        {row: 0, col: 0, value: {kind: "string", value: "Date"}},
        {row: 1, col: 0, styleIndex: 1, value: {kind: "number", value: 45366}},
        {row: 2, col: 0, value: {kind: "number", value: 45366}},
        {row: 3, col: 0, styleIndex: 1, value: {kind: "number", value: 45658}},
      ], ...(kind === "range" ? {autoFilter} : {tables: [{id: 1, name: "Dates", range, hasHeaders: true,
        showTotals: false, showFilterButtons: true, columns: [{id: 1, name: "Date"}], autoFilter,
        style: {firstColumn: false, lastColumn: false, bandedRows: false, bandedColumns: false}}]}),
    }]};
  const adapter = new RuntimeWorkbookXlsxAdapter();
  const imported = await adapter.import(await writeOoxmlArchive(createOoxmlPackage(encodeXlsxCoreWorkbook(source).parts)));
  expect(imported.diagnostics).toEqual([]);
  const loaded = loadWorkbookRuntime(imported.document, {}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  const target = kind === "range" ? {kind, sheetId: "sheet-1"} : {kind, sheetId: "sheet-1", tableId: "xlsx-table-1-1"};
  try {
    expect((await loaded.runtime.execute({kind: "filter.reapply", target})).status).toBe("unchanged");
    expect(loaded.runtime.snapshot().sheet("sheet-1").filteredRows).toEqual({1: true});
    const exported = await adapter.export(loaded.runtime.snapshot().document());
    expect(exported.diagnostics).toEqual([]);
    const reimported = await adapter.import(exported.bytes);
    expect(reimported.diagnostics).toEqual([]);
    expect(Object.keys(reimported.document.tables)).toEqual(kind === "table" ? ["xlsx-table-1-1"] : []);
    const filter = kind === "range" ? reimported.document.sheets["sheet-1"].filters?.default : reimported.document.tables["xlsx-table-1-1"].filter;
    expect(filter?.criteria).toEqual({0: {type: "oneOf", values: [45366], dateGroups: [{grouping: "year", year: 2025}]}});
    expect(filter?.hiddenRows).toEqual({1: true});
    const roundTrip = loadWorkbookRuntime(reimported.document, {}, () => {});
    expect(roundTrip.status).toBe("loaded"); if (roundTrip.status !== "loaded") throw Error(roundTrip.message);
    try {
      expect((await roundTrip.runtime.execute({kind: "filter.reapply", target})).status).toBe("unchanged");
      expect(roundTrip.runtime.snapshot().sheet("sheet-1").filteredRows).toEqual({1: true});
      expect(roundTrip.runtime.snapshot().sheet("sheet-1").hiddenRows).toEqual({});
    } finally {roundTrip.runtime.dispose();}
  } finally {loaded.runtime.dispose();}
});


it.each([false, true])("mixed table literal inference excludes date rounding candidates, non-date overlap=%s", async overlap => {
  const runtime = createWorkbookRuntime({rows: 8, cols: 1}, () => {}), sheetId = "sheet-1";
  const target = {kind: "table" as const, sheetId, tableId: "table-1"};
  const criterion = {type: "oneOf" as const, values: [45366], dateGroups: [{grouping: "day" as const, year: 2024, month: 3, day: 15}]};
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "Date"}, {row: 1, col: 0, input: "45366"},
      {row: 2, col: 0, input: "45366.25"}, {row: 3, col: 0, input: overlap ? "45366.4" : "45367"},
    ]})).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.formatRanges", sheetId,
      ranges: [{start: {row: 0, col: 0}, end: {row: 1048575, col: 0}}], format: {displayFormat: "m/d/yyyy h:mm:ss"}})).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.format", sheetId, writes: [
      {row: 1, col: 0, format: {displayFormat: "General"}},
      ...(overlap ? [{row: 3, col: 0, format: {displayFormat: "General"}}] : []),
    ]})).status).toBe("committed");
    expect((await runtime.execute({kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: 3, col: 0}})).status).toBe("committed");
    expect((await runtime.execute({kind: "filter.set", target, criteria: {0: criterion}})).status).toBe("committed");
    expect((await runtime.execute({kind: "filter.reapply", target})).status).toBe("unchanged");
    expect(runtime.snapshot().sheet(sheetId).filteredRows).toEqual({3: true});
    const adapter = new RuntimeWorkbookXlsxAdapter(), exported = await adapter.export(runtime.snapshot().document());
    expect(exported.diagnostics).toEqual([]);
    const imported = await adapter.import(exported.bytes);
    expect(Object.keys(imported.document.tables)).toEqual(["xlsx-table-1-1"]);
    if (overlap) {
      expect(imported.document.tables["xlsx-table-1-1"].filter).toBeUndefined();
      expect(imported.diagnostics).toHaveLength(1);
      expect(imported.diagnostics[0].message).toContain("rounded numeric values");
      expect(imported.document.sheets[sheetId].hiddenRows).toEqual({3: true});
    } else {
      expect(imported.diagnostics).toEqual([]);
      expect(imported.document.tables["xlsx-table-1-1"].filter?.criteria).toEqual({0: criterion});
      const loaded = loadWorkbookRuntime(imported.document, {}, () => {});
      expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
      try {
        expect((await loaded.runtime.execute({kind: "filter.reapply", target: {...target, tableId: "xlsx-table-1-1"}})).status).toBe("unchanged");
        expect(loaded.runtime.snapshot().sheet(sheetId).filteredRows).toEqual({3: true});
        expect(loaded.runtime.snapshot().sheet(sheetId).hiddenRows).toEqual({});
      } finally {loaded.runtime.dispose();}
    }
  } finally {runtime.dispose();}
});
