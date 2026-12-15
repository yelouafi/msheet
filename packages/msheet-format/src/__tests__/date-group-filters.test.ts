import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter} from "../runtime-msheet-adapter";
import {gzipNativeTestFile, readNativeTestFile} from "./helpers/native-test-file";

it.each(["range", "table"] as const)("native %s date groups retain exact records and reject unknown group fields", async kind => {
  const runtime = createWorkbookRuntime({rows: 8, cols: 2}, error => {throw error;});
  const sheetId = "sheet-1", range = {start: {row: 0, col: 0}, end: {row: 2, col: 0}};
  const criterion = {type: "oneOf" as const, values: ["text"], includeBlank: false,
    dateGroups: [{grouping: "day" as const, year: 1900, month: 2, day: 29}, {grouping: "year" as const, year: 2024}]};
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 1, col: 0, input: "60"}, {row: 2, col: 0, input: "61"},
    ]})).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.formatRanges", sheetId, ranges: [range], format: {displayFormat: "m/d/yyyy"}})).status).toBe("committed");
    if (kind === "table") expect((await runtime.execute({kind: "table.create", sheetId, ...range})).status).toBe("committed");
    const target = kind === "range" ? {kind, sheetId} : {kind, sheetId, tableId: "table-1"};
    expect((await runtime.execute({kind: "filter.set", target, ...(kind === "range" ? {range} : {}), criteria: {0: criterion}})).status).toBe("committed");
    const document = runtime.snapshot().document(), adapter = new RuntimeMsheetFormatAdapter({});
    const exported = await adapter.export(document);
    expect(exported.diagnostics).toEqual([]);
    const envelope = JSON.parse(await readNativeTestFile(exported.bytes));
    const filter = kind === "range" ? envelope.document.sheets[sheetId].filters.default : envelope.document.workbook.tables["table-1"].filter;
    expect(filter.criteria).toEqual({0: criterion});
    const imported = await adapter.import(exported.bytes);
    expect(imported.diagnostics).toEqual([]);
    expect(imported.document).toEqual(document);
    const loaded = loadWorkbookRuntime(imported.document, {}, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
    try {expect(loaded.runtime.snapshot().sheet(sheetId).filteredRows).toEqual({2: true});} finally {loaded.runtime.dispose();}
    filter.criteria[0].dateGroups[0].extra = 1;
    await expect(adapter.import(await gzipNativeTestFile(JSON.stringify(envelope)))).rejects.toMatchObject({code: "invalid-document"});
  } finally {runtime.dispose();}
});
