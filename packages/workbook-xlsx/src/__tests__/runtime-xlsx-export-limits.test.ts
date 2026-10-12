import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {parseRuntimeXlsxWorkbook, serializeRuntimeXlsxWorkbook} from "../runtime";

it.each([
  ["maxExpressionSteps", {maxExpressionSteps: 2}], ["maxMaterializedCells", {maxMaterializedCells: 1}],
  ["maxArrayCells", {maxArrayCells: 1}], ["maxCellReads", {maxCellReads: 1}],
] as const)("exports and round-trips a document while interactive reads remain bounded by %s", async (limit, calculationLimits) => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 4}, () => {});
  try {
    expect(await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
      {row: 8, col: 3, input: "tail"}, {row: 0, col: 0, input: "7"},
      {row: 2, col: 1, input: "=1"}, {row: 4, col: 2, input: "TRUE"},
    ]})).toMatchObject({status: "committed"});
    const original = runtime.snapshot(), document = original.document();
    expect(document.sheets["sheet-1"].cells).toHaveLength(4);
    const options = {calculationLimits};
    const limited = loadWorkbookRuntime(document, options, () => {});
    if (limited.status !== "loaded") throw Error(limited.message);
    try {
      expect(() => limited.runtime.snapshot().nonBlankCells("sheet-1", [
        {start: {row: 0, col: 0}, end: {row: 9, col: 3}},
      ])).toThrow(limit);
      const exported = await serializeRuntimeXlsxWorkbook(document, options);
      expect(exported.warnings).toEqual([]);
      const imported = await parseRuntimeXlsxWorkbook(exported.bytes, options);
      const reopened = loadWorkbookRuntime(imported.document, options, () => {});
      if (reopened.status !== "loaded") throw Error(reopened.message);
      try {
        const snapshot = reopened.runtime.snapshot();
        expect(snapshot.sheets).toHaveLength(1);
        expect(snapshot.document().sheets["sheet-1"].cells).toHaveLength(4);
        expect([[0, 0], [2, 1], [4, 2], [8, 3]].map(([row, col]) => snapshot.cell("sheet-1", {row, col})?.value))
          .toEqual([{kind: "number", value: 7}, {kind: "number", value: 1}, true, "tail"]);
        expect(snapshot.cell("sheet-1", {row: 2, col: 1})?.input).toBe("=1");
        expect(snapshot.document()).toEqual(imported.document);
      } finally {reopened.runtime.dispose();}
      expect(limited.runtime.snapshot().document()).toEqual(document);
    } finally {limited.runtime.dispose();}
    expect(runtime.snapshot()).toBe(original);
    expect(original.document()).toEqual(document);
  } finally {runtime.dispose();}
});

it("exports retained chart source vectors under lowered traversal limits", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {}), sheetId = "sheet-1";
  try {
    expect(await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "1"}, {row: 0, col: 1, input: "10"}, {row: 0, col: 2, input: "100"},
      {row: 1, col: 0, input: "2"}, {row: 1, col: 1, input: "20"}, {row: 1, col: 2, input: "200"},
    ]})).toMatchObject({status: "committed"});
    expect(await runtime.execute({kind: "chart.create", definition: {sheetId, name: "Pie", zIndex: 0,
      anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 300, height: 200},
      chart: {type: "pie", source: {kind: "range", sheetId, orientation: "columns", layout: "bubble",
        range: {start: {row: 0, col: 0}, end: {row: 1, col: 2}}}, series: [{sourceIndex: 1}, {sourceIndex: 0}, {sourceIndex: 2}]},
    }})).toMatchObject({status: "committed"});
    const snapshot = runtime.snapshot(), document = snapshot.document();
    const exported = await serializeRuntimeXlsxWorkbook(document, {calculationLimits: {
      maxExpressionSteps: 1, maxMaterializedCells: 1, maxArrayCells: 1, maxCellReads: 1,
    }});
    expect(exported.warnings).toEqual([{code: "charts", sheetName: "Sheet1",
      message: "A Pie chart with multiple series was exported using only its first series; Pie charts are single-series."}]);
    const imported = await parseRuntimeXlsxWorkbook(exported.bytes);
    const loaded = loadWorkbookRuntime(imported.document, {}, () => {});
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      expect(Object.keys(imported.document.sheetObjects)).toHaveLength(1);
      const chartId = Object.keys(imported.document.sheetObjects)[0];
      const chart = loaded.runtime.snapshot().chartData(chartId)!;
      expect(chart.series).toHaveLength(1);
      expect(chart.series[0].points.map(point => point.y.numericValue)).toEqual([10, 20]);
      expect(chart.categories.map(category => category.text)).toEqual(["1", "2"]);
      expect(loaded.runtime.snapshot().document()).toEqual(imported.document);
    } finally {loaded.runtime.dispose();}
    expect(runtime.snapshot()).toBe(snapshot);
    expect(snapshot.document()).toEqual(document);
  } finally {runtime.dispose();}
});
