import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";

it.each(["list", "timeline"] as const)("checks populated %s slicers across format bytes", async presentation => {
  const runtime = createWorkbookRuntime({rows: 25, cols: 12}, error => {throw error;});
  async function commit(command: WorkbookCommand) {const result = await runtime.execute(command); expect(result, JSON.stringify(result)).toMatchObject({status: "committed"});}
  try {
    await commit({kind: "sheet.create", name: "Report"});
    await commit({kind: "cells.write", sheetId: "sheet-1", writes: [["Day", "Amount"], ["2026-01-02", "3"], ["2026-02-03", "7"]]
      .flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
    const definition = {rowFieldIds: [], columnFieldIds: [], filters: [], repeatItemLabels: false,
      measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum" as const}]};
    await commit({kind: "pivot.create", name: "First", sheetId: "sheet-2", anchor: {row: 0, col: 0}, definition,
      source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}},
        fieldIds: ["day", "amount"], refreshPolicy: "manual"}});
    await commit({kind: "pivot.create", name: "Second", sheetId: "sheet-2", anchor: {row: 8, col: 0}, definition,
      source: {kind: "existing", sourceId: "pivot-source-1"}});
    await commit({kind: "slicer.create", definition: {sheetId: "sheet-1", name: "Days", zIndex: 3,
      anchor: {cell: {row: 4, col: 3}, offsetX: 5, offsetY: 7, width: 240, height: 140},
      slicer: {sourceId: "pivot-source-1", fieldId: "day", pivotTableIds: ["pivot-1", "pivot-2"], presentation,
        ...(presentation === "timeline" ? {timelineLevel: "quarter" as const} : {})}}});
    const first = runtime.snapshot().cell("sheet-1", {row: 1, col: 0})!.value;
    await commit({kind: "slicer.setSelection", objectId: "object-1", values: [first]});
    const before = runtime.snapshot(), source = before.document(), adapter = new RuntimeMsheetFormatAdapter({});
    const exported = await adapter.export(source), imported = await adapter.import(exported.bytes);
    expect(exported.diagnostics).toEqual([]); expect(imported.diagnostics).toEqual([]);
    expect(imported.document).toEqual(source);
    const loaded = loadWorkbookRuntime(imported.document, {}, error => {throw error;});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      for (const row of [1, 9]) expect(loaded.runtime.snapshot().cell("sheet-2", {row, col: 1})?.value).toEqual({kind: "number", value: 3});
      const second = loaded.runtime.snapshot().cell("sheet-1", {row: 2, col: 0})!.value;
      expect(await loaded.runtime.execute({kind: "slicer.setSelection", objectId: "object-1", values: [second]})).toMatchObject({status: "committed"});
      for (const row of [1, 9]) expect(loaded.runtime.snapshot().cell("sheet-2", {row, col: 1})?.value).toEqual({kind: "number", value: 7});
      const changed = loaded.runtime.snapshot().document();
      expect((await adapter.import((await adapter.export(changed)).bytes)).document).toEqual(changed);
    } finally {loaded.runtime.dispose();}
    expect(runtime.snapshot()).toBe(before); expect(before.document()).toEqual(source);
  } finally {runtime.dispose();}
});
