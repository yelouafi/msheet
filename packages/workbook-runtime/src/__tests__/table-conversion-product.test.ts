import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";
const options = {rows: 20, cols: 12, formulaFunctionPacks: FORMULA_FUNCTION_PACKS};

it("preserves formulas and table presentation while revealing filtered rows and chart data in one reversible conversion", async () => {
  const runtime = createWorkbookRuntime(options, () => {});
  async function commit(command: WorkbookCommand) {const result = await runtime.execute(command); expect(result, JSON.stringify(result)).toMatchObject({status: "committed"}); return result;}
  try {
    await commit({kind: "cells.write", sheetId: "sheet-1", writes: [["Label", "Amount", "Doubled"], ["North", "10", ""], ["South", "20", ""]].flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
    await commit({kind: "table.create", sheetId: "sheet-1", name: "Sales", start: {row: 0, col: 0}, end: {row: 2, col: 2}});
    const table = runtime.snapshot().tables["table-1"];
    await commit({kind: "table.setColumnFormula", tableId: table.id, columnId: table.columns[2].id, formula: "=[@Amount]*2", overridePolicy: "replace"});
    await commit({kind: "table.setTotalsVisible", tableId: table.id, visible: true});
    await commit({kind: "table.setColumnTotal", tableId: table.id, columnId: table.columns[1].id, total: {kind: "aggregate", function: "sum"}});
    await commit({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 8, col: 0, input: "=SUM(Sales[Amount])"}]});
    await commit({kind: "filter.set", target: {kind: "table", sheetId: "sheet-1", tableId: table.id}, criteria: {1: {type: "greaterThan", value: 15}}});
    await commit({kind: "chart.create", definition: {sheetId: "sheet-1", name: "Chart", zIndex: 0,
      anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 300, height: 200},
      chart: {type: "column", source: {kind: "table", tableId: table.id, orientation: "columns"}}}});
    const before = runtime.snapshot();
    const result = await commit({kind: "table.convertToRange", tableId: table.id, hiddenHeaderPolicy: "reveal"});
    if (result.status !== "committed") throw Error("Expected conversion");
    const after = runtime.snapshot(), document = after.document();
    expect(document.tables).toEqual({});
    expect(after.sheet("sheet-1").filteredRows).toEqual({});
    expect(Object.values(document.sheets["sheet-1"].filters ?? {})).toHaveLength(0);
    for (const point of [{row: 1, col: 2}, {row: 2, col: 2}, {row: 8, col: 0}]) {
      expect(after.cell("sheet-1", point)?.value).toEqual(before.cell("sheet-1", point)?.value);
      expect(after.cell("sheet-1", point)?.input).not.toContain("Sales[");
      expect(after.cell("sheet-1", point)?.input).not.toContain("[@");
    }
    expect(after.cell("sheet-1", {row: 3, col: 1})?.value).toEqual({kind: "number", value: 30});
    expect(after.cell("sheet-1", {row: 0, col: 0})?.format).toMatchObject({bold: true});
    expect(Object.keys(document.sheets["sheet-1"].borderEdges).length).toBeGreaterThan(0);
    const convertedChart = after.chartData("object-1")!;
    expect(convertedChart.series).toHaveLength(2);
    expect(convertedChart.series.every(series => series.sourceIndex === undefined)).toBe(true);
    expect(convertedChart.categories.map(category => category.text)).toEqual(["North", "South"]);
    expect(convertedChart.series.map(series => series.points.map(point => point.y.numericValue))).toEqual([[10, 20], [20, 40]]);
    const loaded = loadWorkbookRuntime(document, options, () => {});
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {expect(loaded.runtime.snapshot().document()).toEqual(document);} finally {loaded.runtime.dispose();}
    await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
    await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(document);
  } finally {runtime.dispose();}
});

it("rejects hidden-header conversion without its explicit policy and rolls back a later batch failure", async () => {
  const runtime = createWorkbookRuntime(options, () => {});
  try {
    expect(await runtime.execute({kind: "table.create", sheetId: "sheet-1", start: {row: 0, col: 0}, end: {row: 2, col: 0}})).toMatchObject({status: "committed"});
    expect(await runtime.execute({kind: "table.setStyle", tableId: "table-1", options: {showHeaderRow: false}})).toMatchObject({status: "committed"});
    const before = runtime.snapshot();
    expect(await runtime.execute({kind: "table.convertToRange", tableId: "table-1", hiddenHeaderPolicy: "reject"})).toMatchObject({status: "rejected"});
    expect(runtime.snapshot()).toBe(before);
    expect(await runtime.execute({kind: "workbook.batch", commands: [
      {kind: "table.convertToRange", tableId: "table-1", hiddenHeaderPolicy: "reveal"}, {kind: "sheet.delete", sheetId: "missing"},
    ]})).toMatchObject({status: "rejected"});
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});
