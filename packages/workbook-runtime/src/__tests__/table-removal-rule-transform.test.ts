import {expect, it} from "vitest";
import {WorkbookRuntime} from "../WorkbookRuntime";
import type {WorkbookCommand} from "../index";
import {createTableRemovalRuleTransform} from "../features/table-removal-rule-transform";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";

it.each(["unrelated", "removed-owner", "renamed-name"] as const)("preserves %s rule context during table-reference invalidation", async scenario => {
  const runtime = new WorkbookRuntime({rows: 8, cols: 8}, () => {}), sheetId = "sheet-1";
  const commit = async (command: WorkbookCommand) => {
    const result = await runtime.execute(command); expect(result.status, JSON.stringify(result)).toBe("committed");
  };
  try {
    for (const [row, headers, name] of [[1, ["First", "Removed", "Last"], "T"], [4, ["First", "Other", "Last"], "U"]] as const) {
      await commit({kind: "cells.write", sheetId, writes: headers.map((input, index) => ({row, col: index + 1, input}))});
      await commit({kind: "table.create", sheetId, name, start: {row, col: 1}, end: {row: row + 1, col: 3}});
    }
    await commit({kind: "name.setFormula", sheetId, name: "Limit", baseCell: {row: 0, col: 0}, refersTo: "=1"});
    const ranges = (scenario === "unrelated" ? [5] : [2, 5]).map(row => ({start: {row, col: 1}, end: {row, col: 3}}));
    await commit({kind: "conditionalFormat.create", sheetId, definition: {ranges,
      condition: {type: "formula", formula: scenario === "renamed-name" ? "=[@Removed]+Limit>0" : "=[@Removed]>0"}, format: {bold: true}}});
    if (scenario === "renamed-name") await commit({kind: "name.rename", name: "Limit", newName: "Threshold"});
    await commit({kind: "range.shiftCells", sheetId, axis: "column", operation: "delete",
      range: scenario === "removed-owner" ? {start: {row: 1, col: 1}, end: {row: 2, col: 3}}
        : {start: {row: 1, col: 2}, end: {row: 2, col: 2}}});
    await commit({kind: "cells.write", sheetId, writes: [{row: 4, col: 2, input: "Removed"}, {row: 5, col: 2, input: "2"}]});
    for (const col of [1, 2, 3]) expect(runtime.snapshot().format(sheetId, {row: 5, col}).format?.bold === true).toBe(scenario !== "renamed-name");
    if (scenario === "renamed-name") {
      expect(runtime.snapshot().sheet(sheetId).conditionalFormats![0].condition).toEqual({type: "formula", formula: "=#REF!+Threshold>0"});
      const before = runtime.read(), table = before.state.document.tables["table-2"], slot = before.state.document.sheets[sheetId].conditionalFormats![0].formulaBindings![0];
      const removal = {sheetId, tableId: table.id, tableName: table.name, range: table.range, columnNames: ["Removed"], entireTable: false};
      for (const limits of [{maxCellReads: 1}, {maxMaterializedCells: 1}]) {
        const budget = createCalculationBudget(resolveCalculationLimits(limits));
        expect(() => createTableRemovalRuleTransform(before.state.document.tables, [removal], budget)(slot, sheetId)).toThrow("Calculation limit");
        expect(runtime.read()).toBe(before);
      }
    }
  } finally {runtime.dispose();}
});
