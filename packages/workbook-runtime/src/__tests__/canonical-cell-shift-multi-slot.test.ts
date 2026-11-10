import {expandRuns} from "./helpers/expand-rule-runs";
import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type WorkbookRuntime} from "../index";

const sheetId = "sheet-1";
const options = {rows: 100, cols: 26};
const ranges = [{start: {row: 0, col: 0}, end: {row: 99, col: 0}}];
async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const result = await runtime.execute(command);
  expect(result.status, JSON.stringify(result)).toBe("committed");
  if (result.status !== "committed") throw new Error(JSON.stringify(result));
  return result.commit.history;
}

it.each(["conditionalFormat", "validation"] as const)("retains both between slots when only the upper %s operand changes", async family => {
  const runtime = createWorkbookRuntime(options, () => {});
  async function assertUpperOperand(rt: WorkbookRuntime) {
    const sheet = rt.snapshot().document().sheets[sheetId];
    const rules = family === "conditionalFormat" ? sheet.conditionalFormats! : sheet.dataValidationRules!;
    expect(rules).toHaveLength(1);
    expect(rules[0].ranges).toEqual(ranges);
    expect(rules[0].formulaBindings).toHaveLength(2);
    expect(rules[0].formulaBindings!.map(slot => slot.bindings.length)).toEqual([1, 2]);
    const instances = expandRuns(rt.snapshot().ruleFormulaRuns({sheetId, ruleId: rules[0].id, family, maxRuns: 100}));
    expect(instances).toHaveLength(100);
    expect(instances!.filter(instance => instance.cell.row === 3)).toEqual([
      {cell: {row: 3, col: 0}, formulas: [{formula: "=$B$1", input: "=$B$1"}, {formula: "=C2", input: "=C6"}]},
    ]);
    expect(rt.snapshot().cell(sheetId, {row: 3, col: 0})?.value).toEqual({kind: "number", value: 5});
    expect(rt.snapshot().cell(sheetId, {row: 5, col: 2})?.value).toEqual({kind: "number", value: 10});
    if (family === "conditionalFormat") expect(rt.snapshot().format(sheetId, {row: 3, col: 0}).format?.bold).toBe(true);
    else {
      const before = rt.snapshot();
      const result = await rt.execute({kind: "cells.write", sheetId, writes: [{row: 3, col: 0, input: "5"}]});
      expect(result.status).toBe("unchanged");
      expect(result.validation).toBeUndefined();
      expect(rt.snapshot()).toBe(before);
    }
  }
  try {
    await commit(runtime, {kind: "cells.write", sheetId, writes: [
      {row: 0, col: 1, input: "0"}, {row: 3, col: 0, input: "5"}, {row: 4, col: 2, input: "10"},
    ]});
    if (family === "conditionalFormat") await commit(runtime, {kind: "conditionalFormat.create", sheetId, definition: {
      ranges, formulaAnchor: {row: 0, col: 0}, condition: {type: "cellValue", operator: "between",
        value: {kind: "formula", formula: "=$B$1"}, value2: {kind: "formula", formula: "=C2"}}, format: {bold: true},
    }});
    else await commit(runtime, {kind: "dataValidation.create", sheetId, definition: {
      ranges, condition: {kind: "number", mode: "decimal", operator: "between", formulaAnchor: {row: 0, col: 0},
        operand: {kind: "formula", formula: "=$B$1"}, operand2: {kind: "formula", formula: "=C2"}},
      allowBlank: false, invalidBehavior: "warn",
    }});
    const before = runtime.snapshot().document();
    const history = await commit(runtime, {kind: "range.shiftCells", sheetId, operation: "insert", axis: "row",
      range: {start: {row: 4, col: 2}, end: {row: 4, col: 2}}});
    const after = runtime.snapshot().document();
    await assertUpperOperand(runtime);
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw new Error(JSON.stringify(loaded));
    try {
      expect(loaded.runtime.snapshot().document()).toEqual(after);
      await assertUpperOperand(loaded.runtime);
    } finally {loaded.runtime.dispose();}
    expect((await runtime.restore(history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(before);
    expect((await runtime.restore(history, "redo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(after);
    await assertUpperOperand(runtime);
  } finally {runtime.dispose();}
});
