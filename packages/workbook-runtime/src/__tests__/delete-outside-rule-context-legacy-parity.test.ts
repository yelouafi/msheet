import {expect, it} from "vitest";
import {WorkbookRuntime} from "../WorkbookRuntime";
import {loadWorkbookRuntime, type WorkbookCommand} from "../index";
import {createRuleFormulaBindingReader} from "../features/rule-formula-binding-reader";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";

it("invalidates all six CF and DV slots across missing-column and outside-table contexts", async () => {
  const runtime = new WorkbookRuntime({rows: 6, cols: 10}, () => {}), sheetId = "sheet-1";
  const commit = async (command: WorkbookCommand) => {const result = await runtime.execute(command); expect(result.status, JSON.stringify(result)).toBe("committed"); return result;};
  try {
    for (const [col, headers, name] of [[1, ["First", "Removed", "Last"], "T"], [5, ["First", "Other", "Last"], "U"]] as const) {
      await commit({kind: "cells.write", sheetId, writes: headers.map((input, index) => ({row: 1, col: col + index, input}))});
      await commit({kind: "table.create", sheetId, name, start: {row: 1, col}, end: {row: 2, col: col + 2}});
    }
    const ranges = [{start: {row: 2, col: 1}, end: {row: 2, col: 7}}];
    const first = {kind: "formula" as const, formula: "=[@Removed]"}, second = {kind: "formula" as const, formula: "=[@Removed]+H2"};
    await commit({kind: "conditionalFormat.create", sheetId, definition: {ranges, condition: {type: "cellValue", operator: "between", value: first, value2: second}, format: {bold: true}}});
    await commit({kind: "conditionalFormat.create", sheetId, definition: {ranges, condition: {type: "colorScale", minColor: "#000000", maxColor: "#ffffff",
      min: {type: "formula", value: first}, max: {type: "formula", value: second}}, format: {}}});
    await commit({kind: "dataValidation.create", sheetId, definition: {ranges, condition: {kind: "number", mode: "wholeNumber", operator: "between", operand: first, operand2: second,
      formulaAnchor: ranges[0].start}, allowBlank: true, invalidBehavior: "reject"}});
    const before = runtime.snapshot(), original = before.document();
    const result = await commit({kind: "range.shiftCells", sheetId, operation: "delete", axis: "column", range: {start: {row: 1, col: 2}, end: {row: 2, col: 2}}});
    if (result.status !== "committed") throw Error(JSON.stringify(result));
    const after = runtime.snapshot(), deleted = after.document(), sheet = runtime.read().state.document.sheets[sheetId];
    expect(sheet.conditionalFormats![0].condition).toMatchObject({value: {formula: "=#REF!"}, value2: {formula: "=#REF!+G2"}});
    expect(sheet.conditionalFormats![1].condition).toMatchObject({min: {value: {formula: "=#REF!"}}, max: {value: {formula: "=#REF!+G2"}}});
    expect(sheet.dataValidationRules![0].condition).toMatchObject({operand: {formula: "=#REF!"}, operand2: {formula: "=#REF!+G2"}});
    for (const rule of [...sheet.conditionalFormats!, ...sheet.dataValidationRules!]) {
      expect(rule.ranges).toEqual([{start: {row: 2, col: 1}, end: {row: 2, col: 6}}]);
      const reader = createRuleFormulaBindingReader(rule.formulaBindings!.map(slot => ({...slot, sheetId, ruleId: rule.id})), createCalculationBudget(resolveCalculationLimits()));
      for (const slot of rule.formulaBindings!) for (let col = 1; col <= 6; col++)
        expect(reader.resolve({sheetId, ruleId: rule.id, formula: slot.formula, cell: {row: 2, col}})).toContain("#REF!");
    }
    expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(original);
    expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(deleted);
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(deleted)), {}, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {expect(loaded.runtime.snapshot().document()).toEqual(deleted);} finally {loaded.runtime.dispose();}
    expect(before.document()).toEqual(original); expect(after.document()).toEqual(deleted);
  } finally {runtime.dispose();}
});
