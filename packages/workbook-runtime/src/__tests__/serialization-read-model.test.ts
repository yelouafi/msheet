import {expandRuns} from "./helpers/expand-rule-runs";
import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";

it("serializes retained content with document bounds while interactive discovery stays bounded", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 4}, () => {});
  try {
    expect(await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
      {row: 8, col: 3, input: "tail"}, {row: 0, col: 0, input: "7"}, {row: 2, col: 1, input: "=1"},
    ]})).toMatchObject({status: "committed"});
    const retained = runtime.snapshot().serializationReadModel();
    const loaded = loadWorkbookRuntime(runtime.snapshot().document(), {calculationLimits: {
      maxExpressionSteps: 2, maxMaterializedCells: 1, maxArrayCells: 1, maxCellReads: 1,
    }}, () => {});
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      const snapshot = loaded.runtime.snapshot(), document = snapshot.document(), view = snapshot.serializationReadModel();
      const range = {start: {row: 0, col: 0}, end: {row: 9, col: 3}};
      expect(Object.keys(view)).toHaveLength(9);
      expect(view.isFormulaFunction("UNREGISTERED_FUNCTION")).toBe(false);
      expect(view.sheets).toHaveLength(1);
      expect(view.document()).toEqual(document);
      expect(view.nonBlankCells("sheet-1", [range, range]).map(({row, col, cell}) => [row, col, cell.value]))
        .toEqual([[0, 0, {kind: "number", value: 7}], [2, 1, {kind: "number", value: 1}], [8, 3, "tail"]]);
      expect(() => view.nonBlankCells("sheet-1", [range], 2)).toThrow("maxArrayCells");
      expect(() => view.nonBlankCells("sheet-1", [{start: {row: 10, col: 0}, end: {row: 10, col: 0}}])).toThrow("Snapshot cell is outside the worksheet.");
      expect(() => snapshot.nonBlankCells("sheet-1", [range])).toThrow("maxExpressionSteps");
      expect(() => snapshot.findCells({query: "tail"})).toThrow("maxExpressionSteps");
      expect(loaded.runtime.snapshot()).toBe(snapshot);
      expect(snapshot.document()).toEqual(document);
      expect(await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "99"}]})).toMatchObject({status: "committed"});
      expect(retained.cell("sheet-1", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 7});
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});

it("serializes rule bindings, names and chart vectors without calculation budgets or publication", async () => {
  const runtime = createWorkbookRuntime({rows: 12, cols: 8}, () => {}), sheetId = "sheet-1";
  const commit = async (command: WorkbookCommand) => expect(await runtime.execute(command)).toMatchObject({status: "committed"});
  try {
    await commit({kind: "cells.write", sheetId, writes: [
      {row: 1, col: 1, input: "Amount"}, {row: 1, col: 2, input: "Probe"},
      {row: 2, col: 1, input: "7"}, {row: 2, col: 2, input: "8"},
    ]});
    await commit({kind: "table.create", sheetId, name: "T", start: {row: 1, col: 1}, end: {row: 2, col: 2}});
    await commit({kind: "conditionalFormat.create", sheetId, definition: {
      ranges: [{start: {row: 2, col: 1}, end: {row: 2, col: 2}}],
      condition: {type: "formula", formula: "=[@Amount]>0"}, format: {italic: true},
    }});
    await commit({kind: "name.setFormula", sheetId, name: "CurrentAmount", baseCell: {row: 0, col: 0}, refersTo: "=[@Amount]"});
    await commit({kind: "name.setRange", sheetId, name: "Static", start: {row: 1, col: 1}, end: {row: 2, col: 2}});
    await commit({kind: "table.convertToRange", tableId: "table-1", hiddenHeaderPolicy: "reveal"});
    await commit({kind: "chart.create", definition: {sheetId, name: "Chart", zIndex: 0,
      anchor: {cell: {row: 5, col: 0}, offsetX: 0, offsetY: 0, width: 300, height: 200},
      chart: {type: "column", source: {kind: "range", sheetId, orientation: "columns", range: {start: {row: 1, col: 1}, end: {row: 2, col: 2}}}},
    }});
    const loaded = loadWorkbookRuntime(runtime.snapshot().document(), {calculationLimits: {
      maxExpressionSteps: 1, maxMaterializedCells: 1, maxArrayCells: 1, maxCellReads: 1,
    }}, () => {});
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      const snapshot = loaded.runtime.snapshot(), document = snapshot.document(), view = snapshot.serializationReadModel();
      const rules = document.sheets[sheetId].conditionalFormats!;
      expect(rules).toHaveLength(1);
      const query = {sheetId, ruleId: rules[0].id, family: "conditionalFormat" as const, maxRuns: 2};
      expect(expandRuns(view.ruleFormulaRuns(query))!.map(({cell, formulas}) => [cell, formulas.map(formula => formula.input)]))
        .toEqual([[{row: 2, col: 1}, ["=Sheet1!$B3>0"]], [{row: 2, col: 2}, ["=Sheet1!$B3>0"]]]);
      expect(() => view.ruleFormulaRuns({...query, maxRuns: 1})).toThrow("maxMaterializedCells");
      expect(() => snapshot.ruleFormulaRuns(query)).toThrow("maxMaterializedCells");
      expect(Object.keys(document.namedRanges)).toHaveLength(2);
      const key = Object.keys(document.namedRanges).find(key => document.namedRanges[key].name === "CurrentAmount")!;
      expect(view.definedNameFormula(key, sheetId, {row: 2, col: 2})).toEqual({input: "=Sheet1!$B3", referenceSheetId: sheetId});
      expect(() => snapshot.definedNameFormula(key, sheetId, {row: 2, col: 2})).toThrow();
      expect(view.staticNamedReference(sheetId, "Static")).toMatchObject({status: "resolved", areas: [
        {sheetId, range: {start: {row: 1, col: 1}, end: {row: 2, col: 2}}},
      ]});
      expect(() => snapshot.staticNamedReference(sheetId, "Static")).toThrow();
      expect(Object.keys(document.sheetObjects)).toHaveLength(1);
      const chartId = Object.keys(document.sheetObjects)[0];
      const chart = view.chartSeriesDefinitions(chartId)!;
      expect(chart.series).toHaveLength(1);
      expect(chart.seriesNames).toEqual(["Probe"]);
      expect(chart.sourceSeries).toHaveLength(1);
      expect(chart.sourceSeries![0].valuesSource).toEqual({sheetId, range: {start: {row: 2, col: 2}, end: {row: 2, col: 2}}});
      expect(() => snapshot.chartSeriesDefinitions(chartId)).toThrow();
      expect(loaded.runtime.snapshot()).toBe(snapshot);
      expect(snapshot.document()).toEqual(document);
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});
