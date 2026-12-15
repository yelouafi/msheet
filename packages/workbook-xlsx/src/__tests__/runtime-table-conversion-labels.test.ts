import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "@msheet/workbook-runtime";
import {parseRuntimeXlsxWorkbook, serializeRuntimeXlsxWorkbook} from "../runtime";

it("retains disambiguated table chart labels through conversion and XLSX bytes", async () => {
  const runtime = createWorkbookRuntime({rows: 15, cols: 12}, () => {}), sheetId = "sheet-1";
  async function commit(command: WorkbookCommand) {expect(await runtime.execute(command)).toMatchObject({status: "committed"});}
  try {
    await commit({kind: "cells.write", sheetId, writes: [["Month", "Amount"], ["Jan", "10"], ["Feb", "20"]]
      .flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
    await commit({kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: 2, col: 1}});
    const table = runtime.snapshot().tables["table-1"];
    await commit({kind: "chart.create", definition: {sheetId, name: "Repeated", zIndex: 0,
      anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 300, height: 200},
      chart: {type: "column", source: {kind: "table", tableId: table.id, orientation: "columns",
        columnIds: [table.columns[0].id, table.columns[1].id, table.columns[1].id]}}}});
    expect(runtime.snapshot().chartData("object-1")?.series.map(series => series.name)).toEqual(["Amount", "Amount 2"]);
    await commit({kind: "table.convertToRange", tableId: table.id, hiddenHeaderPolicy: "reveal"});
    const before = runtime.snapshot().document(), exported = await serializeRuntimeXlsxWorkbook(before);
    expect(exported.warnings).toEqual([]);
    const imported = await parseRuntimeXlsxWorkbook(exported.bytes, {}, {timeZoneOffsetMinutes: 0, time: 1000, randomSeed: 42});
    expect(imported.warnings).toEqual([]);
    const loaded = loadWorkbookRuntime(imported.document, {}, () => {});
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      const chart = Object.values(imported.document.sheetObjects).find(object => object.kind === "chart")!;
      const data = loaded.runtime.snapshot().chartData(chart.id)!;
      expect(data.categories.map(category => category.text)).toEqual(["Jan", "Feb"]);
      expect(data.series.map(series => ({name: series.name, values: series.points.map(point => point.y.numericValue)})))
        .toEqual([{name: "Amount", values: [10, 20]}, {name: "Amount 2", values: [10, 20]}]);
      expect(loaded.runtime.snapshot().document()).toEqual(imported.document);
    } finally {loaded.runtime.dispose();}
    expect(runtime.snapshot().document()).toEqual(before);
  } finally {runtime.dispose();}
});
