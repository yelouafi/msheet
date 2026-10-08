import {expect, it} from "vitest";
import {loadWorkbookRuntime, type WorkbookCommand} from "../index";
import {WorkbookRuntime} from "../WorkbookRuntime";
import {createRuleFormulaBindingReader} from "../features/rule-formula-binding-reader";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";

it.each(["conditional-format", "data-validation"] as const)("keeps surviving table contexts distinct for shared %s deletion", async kind => {
  const runtime = new WorkbookRuntime({rows: 8, cols: 8}, () => {}), sheetId = "sheet-1";
  const commit = async (command: WorkbookCommand) => {
    const result = await runtime.execute(command); expect(result.status, JSON.stringify(result)).toBe("committed"); return result;
  };
  try {
    await commit({kind: "cells.write", sheetId, writes: [1, 4].flatMap(row => ["First", "Removed", "Last"].map((input, index) => ({row, col: index + 1, input})))});
    for (const [row, name] of [[1, "T"], [4, "U"]] as const)
      await commit({kind: "table.create", sheetId, name, start: {row, col: 1}, end: {row: row + 1, col: 3}});
    const ranges = [2, 5].map(row => ({start: {row, col: 1}, end: {row, col: 3}}));
    await commit(kind === "conditional-format" ? {kind: "conditionalFormat.create", sheetId, definition: {
      ranges, condition: {type: "formula", formula: "=[@Removed]>0"}, format: {bold: true}}}
      : {kind: "dataValidation.create", sheetId, definition: {ranges, condition: {kind: "customFormula", formula: "=[@Removed]>0", formulaAnchor: ranges[0].start}, allowBlank: true, invalidBehavior: "reject"}});
    const before = runtime.snapshot(), original = before.document();
    const result = await commit({kind: "range.shiftCells", sheetId, axis: "column", operation: "delete",
      range: {start: {row: 1, col: 2}, end: {row: 2, col: 2}}});
    if (result.status !== "committed") throw Error(JSON.stringify(result));
    const after = runtime.snapshot(), deleted = after.document();
    const authored = runtime.read().state.document.sheets[sheetId];
    const rule = kind === "conditional-format" ? authored.conditionalFormats![0] : authored.dataValidationRules![0];
    expect(rule.ranges).toEqual([{start: {row: 2, col: 1}, end: {row: 2, col: 2}}, ranges[1]]);
    const reader = createRuleFormulaBindingReader(rule.formulaBindings!.map(slot => ({...slot, sheetId, ruleId: rule.id})), createCalculationBudget(resolveCalculationLimits()));
    for (const [row, columns, expected] of [[2, [1, 2], "=#REF!>0"], [5, [1, 2, 3], "=[@Removed]>0"]] as const)
      for (const col of columns) expect(reader.resolve({sheetId, ruleId: rule.id, formula: rule.formulaBindings![0].formula, cell: {row, col}})).toBe(expected);
    expect(after.tables["table-1"].columns.map(column => column.name)).toEqual(["First", "Last"]);
    expect(after.tables["table-2"].columns.map(column => column.name)).toEqual(["First", "Removed", "Last"]);
    expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(original);
    expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(deleted);
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(deleted)), {}, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {expect(loaded.runtime.snapshot().document()).toEqual(deleted);} finally {loaded.runtime.dispose();}
    // Check consumers as well as the resolved formula text. The unaffected
    // table must still react to its own Removed column after publication.
    await commit({kind: "cells.write", sheetId, writes: [{row: 5, col: 2, input: "2"}]});
    if (kind === "conditional-format") {
      for (const col of [1, 2, 3]) expect(runtime.snapshot().format(sheetId, {row: 5, col}).format?.bold).toBe(true);
      for (const col of [1, 2]) expect(runtime.snapshot().format(sheetId, {row: 2, col}).format?.bold).not.toBe(true);
      await commit({kind: "cells.write", sheetId, writes: [{row: 5, col: 2, input: "-1"}]});
      for (const col of [1, 2, 3]) expect(runtime.snapshot().format(sheetId, {row: 5, col}).format?.bold).not.toBe(true);
    } else {
      await commit({kind: "cells.write", sheetId, writes: [{row: 5, col: 1, input: "9"}]});
      // Existing custom-validation semantics disable a rule whose formula
      // evaluates to an error; the unaffected table must still enforce it.
      await commit({kind: "cells.write", sheetId, writes: [{row: 2, col: 1, input: "9"}]});
      const accepted = runtime.snapshot();
      expect(await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 5, col: 2, input: "-1"}]})).toMatchObject({status: "rejected", code: "dataValidation"});
      expect(runtime.snapshot()).toBe(accepted);
    }
    expect(before.document()).toEqual(original); expect(after.document()).toEqual(deleted);
  } finally {runtime.dispose();}
});
