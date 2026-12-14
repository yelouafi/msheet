import {expect, it} from "vitest";
import {readOoxmlArchive} from "@msheet/ooxml";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "@msheet/workbook-runtime";
import {RuntimeWorkbookXlsxAdapter} from "../runtime";

it.each(["range", "table"] as const)("omits groups-only and mixed date-group columns from XLSX %s filters with explicit losses", async kind => {
  const runtime = createWorkbookRuntime({rows: 8, cols: 3}, () => {}), sheetId = "sheet-1";
  const commit = async (command: WorkbookCommand) => expect(await runtime.execute(command)).toMatchObject({status: "committed"});
  try {
    await commit({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "Keep"}, {row: 0, col: 1, input: "Groups"}, {row: 0, col: 2, input: "Mixed"},
      {row: 1, col: 0, input: "yes"}, {row: 1, col: 1, input: "45366"}, {row: 1, col: 2, input: "45366"},
      {row: 2, col: 0, input: "yes"}, {row: 2, col: 1, input: "45397"}, {row: 2, col: 2, input: "45397"},
    ]});
    const range = {start: {row: 0, col: 0}, end: {row: 2, col: 2}};
    await commit({kind: "cells.formatRanges", sheetId, ranges: [range], format: {displayFormat: "m/d/yyyy"}});
    if (kind === "table") await commit({kind: "table.create", sheetId, ...range});
    await commit({kind: "filter.set", target: kind === "range" ? {kind, sheetId} : {kind, sheetId, tableId: "table-1"},
      ...(kind === "range" ? {range} : {}), criteria: {
        0: {type: "equals", value: "yes"},
        1: {type: "oneOf", values: [], dateGroups: [{grouping: "month", year: 2024, month: 3}]},
        2: {type: "oneOf", values: [45397], dateGroups: [{grouping: "month", year: 2024, month: 3}]},
      }});
    expect(runtime.snapshot().sheet(sheetId).filteredRows).toEqual({2: true});
    const adapter = new RuntimeWorkbookXlsxAdapter(), exported = await adapter.export(runtime.snapshot().document());
    const archive = await readOoxmlArchive(exported.bytes);
    const xml = new TextDecoder().decode(archive.parts.get(kind === "range" ? "xl/worksheets/sheet1.xml" : "xl/tables/table1.xml"));
    expect(xml.match(/<filterColumn\b/g)).toHaveLength(1);
    expect(xml).toContain('colId="0"');
    expect(xml).not.toContain('colId="1"');
    expect(xml).not.toContain('colId="2"');
    expect(exported.diagnostics).toEqual([
      {severity: "warning", code: "tables-and-filters", sheetName: "Sheet1",
        message: "Date-group filter on column B was not exported; Excel will show the rows msheet hid but cannot reapply the criterion."},
      {severity: "warning", code: "tables-and-filters", sheetName: "Sheet1",
        message: "Date-group filter on column C was not exported; Excel will show the rows msheet hid but cannot reapply the criterion."},
    ]);
    const imported = await adapter.import(exported.bytes);
    expect(imported.diagnostics).toEqual([]);
    const filter = kind === "range" ? imported.document.sheets[sheetId].filters?.default : Object.values(imported.document.tables)[0].filter;
    expect(filter?.criteria).toEqual({0: {type: "equals", value: "yes"}});
    const loaded = loadWorkbookRuntime(imported.document, {}, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      expect(loaded.runtime.snapshot().sheet(sheetId).filteredRows).toEqual({2: true});
      expect(loaded.runtime.snapshot().sheet(sheetId).hiddenRows).toEqual({});
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});
