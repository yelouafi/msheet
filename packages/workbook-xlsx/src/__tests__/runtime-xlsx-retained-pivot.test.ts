import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "@msheet/workbook-runtime";
import {readXlsx, writeXlsx} from "@msheet/xlsx";
import {parseRuntimeXlsxWorkbook, serializeRuntimeXlsxWorkbook} from "../runtime";

it.each(["range", "table"] as const)("honors retained %s cache data and an explicit refresh-on-load request", async kind => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 12}, () => {});
  async function commit(command: WorkbookCommand) {expect(await runtime.execute(command)).toMatchObject({status: "committed"});}
  try {
    await commit({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "10"}]});
    if (kind === "table") await commit({kind: "table.create", sheetId: "sheet-1", start: {row: 0, col: 0}, end: {row: 1, col: 0}});
    const table = Object.values(runtime.snapshot().tables)[0];
    await commit({kind: "pivot.create", name: "Report", sheetId: "sheet-1", anchor: {row: 0, col: 5},
      source: kind === "range" ? {kind, sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, fieldIds: ["amount"], refreshPolicy: "manual"}
        : {kind, tableId: table.id, refreshPolicy: "manual"},
      definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", caption: "Total", sourceFieldId: kind === "range" ? "amount" : table.columns[0].id, summarizeBy: "sum"}]}});
    await commit({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "99"}]});
    const original = runtime.snapshot(), exported = await serializeRuntimeXlsxWorkbook(original.document());
    const {workbook} = await readXlsx(exported.bytes);
    for (const refreshOnLoad of [false, true]) {
      const bytes = await writeXlsx({...workbook, pivotCaches: workbook.pivotCaches!.map(cache => ({...cache, refreshOnLoad}))});
      const imported = await parseRuntimeXlsxWorkbook(bytes, {}, {timeZoneOffsetMinutes: 0, time: 1000, randomSeed: 42});
      const loaded = loadWorkbookRuntime(imported.document, {}, () => {});
      if (loaded.status !== "loaded") throw new Error(loaded.message);
      try {
        expect(loaded.runtime.snapshot().document()).toEqual(imported.document);
        expect(loaded.runtime.snapshot().cell("sheet-1", {row: 1, col: 6})?.value).toEqual({kind: "number", value: refreshOnLoad ? 99 : 10});
        expect(loaded.runtime.snapshot().cell("sheet-1", {row: 1, col: 0})?.value).toEqual({kind: "number", value: 99});
        expect(await loaded.runtime.execute({kind: "pivot.refresh", pivotIds: Object.keys(imported.document.pivotTables)})).toMatchObject({status: "committed"});
        expect(loaded.runtime.snapshot().cell("sheet-1", {row: 1, col: 6})?.value).toEqual({kind: "number", value: 99});
      } finally {loaded.runtime.dispose();}
    }
    expect(runtime.snapshot()).toBe(original);
  } finally {runtime.dispose();}
});
