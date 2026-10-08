import {expect, it, vi} from "vitest";
import {WorkbookRuntime} from "../WorkbookRuntime";
import {loadWorkbookRuntime, type WorkbookCommand} from "../index";
import {createRuleFormulaBindingReader} from "../features/rule-formula-binding-reader";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";

type Mode = "doomed-cf" | "doomed-dv" | "single" | "multiple";
async function verify(mode: Mode) {
  const runtime = new WorkbookRuntime({rows: 8, cols: 8}, () => {}), sheetId = "sheet-1";
  const commit = async (command: WorkbookCommand) => {
    const result = await runtime.execute(command); expect(result.status, JSON.stringify(result)).toBe("committed"); return result;
  };
  try {
    for (const [row, name] of [[1, "T"], [4, "U"]] as const) {
      await commit({kind: "cells.write", sheetId, writes: ["First", "Removed", "Last"].map((input, index) => ({row, col: 1 + index, input}))});
      await commit({kind: "table.create", sheetId, name, start: {row, col: 1}, end: {row: row + 1, col: 3}});
    }
    const deletion = {start: {row: 1, col: 2}, end: {row: mode === "multiple" ? 5 : 2, col: 2}};
    const ranges = mode.startsWith("doomed") ? [deletion] : (mode === "multiple" ? [2, 5] : [2]).map(row => ({start: {row, col: 1}, end: {row, col: 3}}));
    const formula = mode === "multiple" ? "=[@Removed]+[@[Removed]]+T[Removed]+U[Removed]" : "=[@Removed]>0";
    if (mode !== "doomed-dv") await commit({kind: "conditionalFormat.create", sheetId, definition: {ranges, condition: {type: "formula", formula}, format: {bold: true}}});
    if (mode === "single" || mode === "doomed-dv") await commit({kind: "dataValidation.create", sheetId, definition: {
      ranges, condition: {kind: "customFormula", formula, formulaAnchor: ranges[0].start}, allowBlank: true, invalidBehavior: "reject"}});
    const before = runtime.snapshot(), original = before.document(), listener = vi.fn(), unsubscribe = runtime.subscribe(listener);
    const result = await commit({kind: "range.shiftCells", sheetId, operation: "delete", axis: "column", range: deletion});
    unsubscribe(); if (result.status !== "committed") throw Error(JSON.stringify(result));
    const after = runtime.snapshot(), deleted = after.document();
    expect(after.tables["table-1"].columns.map(column => column.name)).toEqual(["First", "Last"]);
    expect(after.tables["table-2"].columns.map(column => column.name)).toEqual(mode === "multiple" ? ["First", "Last"] : ["First", "Removed", "Last"]);
    const inspect = (target: Pick<WorkbookRuntime, "snapshot">) => {
      const sheet = target.snapshot().document().sheets[sheetId];
      const rules = [...(sheet.conditionalFormats ?? []), ...(sheet.dataValidationRules ?? [])];
      if (mode.startsWith("doomed")) {expect(rules).toEqual([]); return;}
      expect(rules).toHaveLength(mode === "single" ? 2 : 1);
      const expected = mode === "multiple" ? "=#REF!+#REF!+#REF!+#REF!" : "=#REF!>0";
      for (const rule of rules) {
        expect(rule.condition).toMatchObject({formula: expected});
        expect(rule.ranges).toEqual((mode === "multiple" ? [2, 5] : [2]).map(row => ({start: {row, col: 1}, end: {row, col: 2}})));
        const reader = createRuleFormulaBindingReader(rule.formulaBindings!.map(slot => ({...slot, sheetId, ruleId: rule.id})), createCalculationBudget(resolveCalculationLimits()));
        for (const range of rule.ranges) for (let col = range.start.col; col <= range.end.col; col++)
          expect(reader.resolve({sheetId, ruleId: rule.id, formula: rule.formulaBindings![0].formula, cell: {row: range.start.row, col}})).toBe(expected);
      }
    };
    inspect(runtime);
    expect(listener).toHaveBeenCalledTimes(1); expect(after.revision).toBe(before.revision + 1);
    expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(original);
    expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(deleted);
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(deleted)), {}, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {expect(loaded.runtime.snapshot().document()).toEqual(deleted); inspect(loaded.runtime);} finally {loaded.runtime.dispose();}
    expect(before.document()).toEqual(original); expect(after.document()).toEqual(deleted);
  } finally {runtime.dispose();}
}

it.each(["doomed-cf", "doomed-dv"] as const)("removes %s coverage without a structured-reference conflict", async mode => {await verify(mode);});
it("invalidates both implicit rules confined to the affected table", async () => {await verify("single");});
it("invalidates every implicit and explicit occurrence when both tables lose the column", async () => {await verify("multiple");});
