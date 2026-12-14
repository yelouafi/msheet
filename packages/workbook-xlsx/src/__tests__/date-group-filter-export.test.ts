import {expect, it} from "vitest";
import {readOoxmlArchive} from "@msheet/ooxml";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "@msheet/workbook-runtime";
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
