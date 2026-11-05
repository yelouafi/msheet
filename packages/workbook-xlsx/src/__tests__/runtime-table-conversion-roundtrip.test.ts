import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "@msheet/workbook-runtime";
import {parseRuntimeXlsxWorkbook, serializeRuntimeXlsxWorkbook} from "../runtime";

it("preserves converted table formulas, chart labels and retained Pivot data through XLSX bytes", async () => {
  const runtime = createWorkbookRuntime({rows: 30, cols: 15}, () => {}), sheetId = "sheet-1";
  async function commit(command: WorkbookCommand) {expect(await runtime.execute(command)).toMatchObject({status: "committed"});}
  try {
    await commit({kind: "cells.write", sheetId, writes: [["Month", "Amount", "Doubled"], ["Jan", "10", ""], ["Feb", "20", ""]]
      .flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
    await commit({kind: "table.create", sheetId, name: "Sales", start: {row: 0, col: 0}, end: {row: 2, col: 2}});
    await commit({kind: "cells.write", sheetId, writes: [{row: 1, col: 2, input: "=[@Amount]*2"}, {row: 2, col: 2, input: "=[@Amount]*2"}]});
    const table = runtime.snapshot().tables["table-1"];
    await commit({kind: "pivot.create", name: "Report", sheetId, anchor: {row: 0, col: 5},
      source: {kind: "table", tableId: table.id, refreshPolicy: "manual"},
      definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", caption: "Total", sourceFieldId: table.columns[1].id, summarizeBy: "sum"}]}});
    await commit({kind: "chart.create", definition: {sheetId, name: "Amounts", zIndex: 0,
      anchor: {cell: {row: 6, col: 5}, offsetX: 0, offsetY: 0, width: 300, height: 200},
      chart: {type: "column", source: {kind: "table", tableId: table.id, orientation: "columns"},
        series: [{name: "Amount", valuesSource: {sheetId, range: {start: {row: 1, col: 1}, end: {row: 2, col: 1}}}}]}}});
    await commit({kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "99"}]});
    await commit({kind: "table.convertToRange", tableId: table.id, hiddenHeaderPolicy: "reveal"});
    const converted = runtime.snapshot().document();
    expect(converted.tables).toEqual({});
    const exported = await serializeRuntimeXlsxWorkbook(converted);
    const imported = await parseRuntimeXlsxWorkbook(exported.bytes, {}, {timeZoneOffsetMinutes: 0, time: 1000, randomSeed: 42});
    expect(exported.warnings).toEqual([{code: "pivot-tables", sheetName: "Sheet1",
      message: "Repeated PivotTable item labels are materialized but normalize to Excel's default label layout in the semantic definition."}]);
    expect(imported.warnings).toEqual([]);
    expect(runtime.snapshot().document()).toEqual(converted);
    const loaded = loadWorkbookRuntime(imported.document, {}, () => {});
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      const reopened = loaded.runtime;
      expect(reopened.snapshot().document()).toEqual(imported.document);
      expect(reopened.snapshot().tables).toEqual({});
      expect(reopened.snapshot().cell(sheetId, {row: 1, col: 2})?.value).toEqual({kind: "number", value: 198});
      expect(reopened.snapshot().cell(sheetId, {row: 2, col: 2})?.value).toEqual({kind: "number", value: 40});
      expect(reopened.snapshot().cell(sheetId, {row: 1, col: 6})?.value).toEqual({kind: "number", value: 30});
      const chartId = Object.values(imported.document.sheetObjects).find(object => object.kind === "chart")!.id;
      expect(reopened.snapshot().chartData(chartId)?.categories.map(category => category.text)).toEqual(["Jan", "Feb"]);
      expect(reopened.snapshot().chartData(chartId)?.series[0].points.map(point => point.y.numericValue)).toEqual([99, 20]);
      expect(await reopened.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 0, input: "March"}, {row: 1, col: 1, input: "7"}]})).toMatchObject({status: "committed"});
      expect(reopened.snapshot().chartData(chartId)?.categories.map(category => category.text)).toEqual(["March", "Feb"]);
      expect(reopened.snapshot().chartData(chartId)?.series[0].points.map(point => point.y.numericValue)).toEqual([7, 20]);
      expect(reopened.snapshot().cell(sheetId, {row: 1, col: 2})?.value).toEqual({kind: "number", value: 14});
      expect(reopened.snapshot().cell(sheetId, {row: 1, col: 6})?.value).toEqual({kind: "number", value: 30});
      expect(await reopened.execute({kind: "pivot.refresh", pivotIds: Object.keys(imported.document.pivotTables)})).toMatchObject({status: "committed"});
      expect(reopened.snapshot().cell(sheetId, {row: 1, col: 6})?.value).toEqual({kind: "number", value: 27});
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});

it.each(["headerless", "changed-header"] as const)("warns instead of inventing refresh headers for a %s converted Pivot source", async variant => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 12}, () => {}), sheetId = "sheet-1";
  async function commit(command: WorkbookCommand) {expect(await runtime.execute(command)).toMatchObject({status: "committed"});}
  try {
    await commit({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: variant === "headerless" ? "10" : "Amount"}, {row: 1, col: 0, input: "20"}]});
    await commit({kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: 1, col: 0}, hasHeaders: variant !== "headerless"});
    const table = runtime.snapshot().tables["table-1"];
    await commit({kind: "pivot.create", name: "Report", sheetId, anchor: {row: 0, col: 5},
      source: {kind: "table", tableId: table.id, refreshPolicy: "manual"},
      definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", caption: "Total", sourceFieldId: table.columns[0].id, summarizeBy: "sum"}]}});
    await commit({kind: "table.convertToRange", tableId: table.id, hiddenHeaderPolicy: "reveal"});
    if (variant === "changed-header") await commit({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: ""}]});
    const before = runtime.snapshot().document(), exported = await serializeRuntimeXlsxWorkbook(before);
    expect(exported.warnings).toEqual([{code: "pivot-tables", sheetName: "Sheet1",
      message: 'PivotTable "Report" uses semantics outside the supported export subset and was exported as materialized cells.'}]);
    const imported = await parseRuntimeXlsxWorkbook(exported.bytes, {}, {timeZoneOffsetMinutes: 0, time: 1000, randomSeed: 42});
    expect(imported.document.pivotTables).toEqual({});
    const loaded = loadWorkbookRuntime(imported.document, {}, () => {});
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {expect(loaded.runtime.snapshot().cell(sheetId, {row: 1, col: 6})?.value).toEqual({kind: "number", value: variant === "headerless" ? 30 : 20});}
    finally {loaded.runtime.dispose();}
    expect(runtime.snapshot().document()).toEqual(before);
  } finally {runtime.dispose();}
});
