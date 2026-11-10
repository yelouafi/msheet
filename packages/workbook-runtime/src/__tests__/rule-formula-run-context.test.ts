import {expandRuns} from "./helpers/expand-rule-runs";
import {expect, it} from "vitest";
import {createWorkbookRuntime, CalculationLimitError, type WorkbookCommand} from "../index";

it("reads bounded, immutable caller formulas from each historical table context", async () => {
  const runtime = createWorkbookRuntime({rows: 12, cols: 8}, () => {}), sheetId = "sheet-1";
  const commit = async (command: WorkbookCommand) => expect(await runtime.execute(command)).toMatchObject({status: "committed"});
  try {
    for (const [row, name, headers] of [[1, "T", ["Amount", "Probe"]], [4, "U", ["Probe", "Amount"]]] as const) {
      await commit({kind: "cells.write", sheetId, writes: headers.map((input, i) => ({row, col: i + 1, input}))});
      await commit({kind: "table.create", sheetId, name, start: {row, col: 1}, end: {row: row + 1, col: 2}});
    }
    await commit({kind: "conditionalFormat.create", sheetId, definition: {ranges: [2, 5].map(row => ({start: {row, col: 1}, end: {row, col: 2}})), condition: {type: "formula", formula: "=[@Amount]>0"}, format: {italic: true}}});
    await commit({kind: "table.convertToRange", tableId: "table-1", hiddenHeaderPolicy: "reveal"});
    const snapshot = runtime.snapshot(), ruleId = snapshot.document().sheets[sheetId].conditionalFormats![0].id;
    const query = {sheetId, ruleId, family: "conditionalFormat" as const, maxRuns: 4};
    const instances = expandRuns(snapshot.ruleFormulaRuns(query))!;
    expect(instances.map(instance => [instance.cell, instance.formulas[0].input])).toEqual([
      [{row: 2, col: 1}, "=Sheet1!$B3>0"], [{row: 2, col: 2}, "=Sheet1!$B3>0"],
      [{row: 5, col: 1}, "=Sheet1!$C6>0"], [{row: 5, col: 2}, "=Sheet1!$C6>0"],
    ]);
    expect(Object.isFrozen(snapshot.ruleFormulaRuns(query)![0].formulas)).toBe(true);
    expect(() => snapshot.ruleFormulaRuns({...query, maxRuns: 3})).toThrow(new CalculationLimitError("maxMaterializedCells"));
    expect(runtime.snapshot()).toBe(snapshot);
    await commit({kind: "table.rename", tableId: "table-2", name: "Changed"});
    expect(expandRuns(snapshot.ruleFormulaRuns(query))).toEqual(instances);
  } finally {runtime.dispose();}
});
