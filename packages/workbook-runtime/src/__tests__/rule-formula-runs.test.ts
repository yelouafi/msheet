import {expandRuns} from "./helpers/expand-rule-runs";
import {translateFormulaReferences} from "@msheet/formula-language";
import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";
import {readStructuralFormulaBinding} from "../features/structural-formula-bindings";
import {createUnmeteredBudget} from "../model/calculation-limits";
const sheetId = "sheet-1", host = {id: sheetId, name: "Sheet1"};
const area = (row: number, endRow = row, col = 2, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
const binding = (range: ReturnType<typeof area>, formula: string) => ({range, basis: {formula, anchor: range.start, host, target: host}, transforms: []});

it("overlays all slots into sorted disjoint runs, expands identical instances and retains the published version", () => {
  const runtime = createWorkbookRuntime({rows: 100, cols: 26}, () => {});
  try {
    const document = JSON.parse(JSON.stringify(runtime.snapshot().document()));
    document.sheets[sheetId].conditionalFormats = [{id: "r", priority: 0, ranges: [area(0, 3, 2, 3)],
      formulaAnchor: {row: 0, col: 2}, condition: {type: "cellValue", operator: "between", value: {kind: "formula", formula: "=A1"}, value2: {kind: "formula", formula: "=B1"}},
      format: {bold: true}, formulaBindings: [
        {formula: "=A1", bindings: [binding(area(0, 1, 2, 3), "=A1"), binding(area(2, 3, 2, 3), "=#REF!")]},
        {formula: "=B1", bindings: [binding(area(0, 3, 2), "=B1"), binding(area(0, 3, 3), "=$B$9")]},
      ]}];
    const loaded = loadWorkbookRuntime(document, {}, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {
      const before = loaded.runtime.snapshot(), query = {sheetId, ruleId: "r", family: "conditionalFormat" as const, maxRuns: 4};
      const view = before.serializationReadModel();
      expect(view.ruleFormulaRuns(query)).toEqual([
        {range: area(0, 1), formulas: [{formula: "=A1", input: "=A1"}, {formula: "=B1", input: "=B1"}]},
        {range: area(0, 1, 3), formulas: [{formula: "=A1", input: "=B1"}, {formula: "=B1", input: "=$B$9"}]},
        {range: area(2, 3), formulas: [{formula: "=A1", input: "=#REF!"}, {formula: "=B1", input: "=B3"}]},
        {range: area(2, 3, 3), formulas: [{formula: "=A1", input: "=#REF!"}, {formula: "=B1", input: "=$B$9"}]},
      ]);
      expect(expandRuns(view.ruleFormulaRuns({...query, maxRuns: 8}))).toEqual([
        {cell: {row: 0, col: 2}, formulas: [{formula: "=A1", input: "=A1"}, {formula: "=B1", input: "=B1"}]},
        {cell: {row: 0, col: 3}, formulas: [{formula: "=A1", input: "=B1"}, {formula: "=B1", input: "=$B$9"}]},
        {cell: {row: 1, col: 2}, formulas: [{formula: "=A1", input: "=A2"}, {formula: "=B1", input: "=B2"}]},
        {cell: {row: 1, col: 3}, formulas: [{formula: "=A1", input: "=B2"}, {formula: "=B1", input: "=$B$9"}]},
        {cell: {row: 2, col: 2}, formulas: [{formula: "=A1", input: "=#REF!"}, {formula: "=B1", input: "=B3"}]},
        {cell: {row: 2, col: 3}, formulas: [{formula: "=A1", input: "=#REF!"}, {formula: "=B1", input: "=$B$9"}]},
        {cell: {row: 3, col: 2}, formulas: [{formula: "=A1", input: "=#REF!"}, {formula: "=B1", input: "=B4"}]},
        {cell: {row: 3, col: 3}, formulas: [{formula: "=A1", input: "=#REF!"}, {formula: "=B1", input: "=$B$9"}]},
      ]);
      const runs = view.ruleFormulaRuns(query)!;
      expect(runs).toHaveLength(4); expect(Object.isFrozen(runs[0].formulas)).toBe(true);
      expect(() => view.ruleFormulaRuns({...query, maxRuns: 3})).toThrow("maxMaterializedCells");
      expect(() => view.ruleFormulaRuns({...query, maxRuns: 0})).toThrow("Invalid rule run limit.");
      expect(() => view.ruleFormulaRuns({...query, sheetId: "absent"})).toThrow("Unknown worksheet.");
      expect(() => view.ruleFormulaRuns({...query, ruleId: "absent"})).toThrow("Unknown rule.");
      expect(loaded.runtime.snapshot()).toBe(before); expect(before.document()).toEqual(document);
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});

it.each(["finite", "whole-column", "whole-row", "collapsed"] as const)("returns null runs for unbound %s rules", async coverage => {
  const runtime = createWorkbookRuntime({rows: 100, cols: 26}, () => {});
  try {
    const ranges = coverage === "finite" ? [area(0, 9)] : coverage === "whole-row" ? [area(0, 0, 0, 16383)] : [area(0, 1048575)];
    expect((await runtime.execute({kind: "conditionalFormat.create", sheetId, definition: {ranges,
      condition: {type: "formula", formula: "=C1>5"}, format: {bold: true}}})).status).toBe("committed");
    expect((await runtime.execute({kind: "dataValidation.create", sheetId, definition: {ranges,
      condition: {kind: "customFormula", formula: "=C1>0", formulaAnchor: ranges[0].start}, allowBlank: true, invalidBehavior: "reject"}})).status).toBe("committed");
    if (coverage === "collapsed") expect((await runtime.execute({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "delete", index: 2, count: 1})).status).toBe("committed");
    const before = runtime.snapshot(), sheet = before.document().sheets[sheetId];
    expect(sheet.conditionalFormats).toHaveLength(1); expect(sheet.dataValidationRules).toHaveLength(1);
    for (const [family, rule] of [["conditionalFormat", sheet.conditionalFormats![0]], ["validation", sheet.dataValidationRules![0]]] as const) {
      expect(rule.formulaBindings).toBeUndefined();
      expect(before.serializationReadModel().ruleFormulaRuns({sheetId, ruleId: rule.id, family, maxRuns: 1})).toBeNull();
      expect(before.ruleFormulaRuns({sheetId, ruleId: rule.id, family, maxRuns: 1})).toBeNull();
    }
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});


it("reads every updated off-start operand by direct replay without losing recoverable references", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {});
  async function commit(command: WorkbookCommand) {expect((await runtime.execute(command)).status).toBe("committed");}
  try {
    await commit({kind: "conditionalFormat.create", sheetId, definition: {ranges: [area(0, 3, 2, 4)], formulaAnchor: {row: 0, col: 4},
      condition: {type: "cellValue", operator: "greaterThan", value: {kind: "formula", formula: "=E2"}}, format: {bold: true}}});
    await commit({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "delete", index: 2, count: 1});
    const rule = runtime.snapshot().document().sheets[sheetId].conditionalFormats![0];
    await commit({kind: "conditionalFormat.update", sheetId, ruleId: rule.id, definition: {ranges: rule.ranges, formulaAnchor: rule.formulaAnchor,
      condition: {type: "cellValue", operator: "between", value: {kind: "formula", formula: "=E2"}, value2: {kind: "formula", formula: "=B1"}}, format: {bold: true}}});
    const before = runtime.snapshot(), updated = before.document().sheets[sheetId].conditionalFormats![0];
    expect(updated.formulaBindings).toHaveLength(2);
    expect(updated.formulaBindings![1].bindings).toHaveLength(1);
    expect(updated.formulaBindings![1].bindings[0].basis.anchor).toEqual({row: 0, col: 4});
    expect(updated.formulaBindings![1].bindings[0].transforms).toEqual([]);
    const query = {sheetId, ruleId: rule.id, family: "conditionalFormat" as const};
    const runs = before.serializationReadModel().ruleFormulaRuns({...query, maxRuns: 9})!;
    expect(runs).toHaveLength(6);
    const instances = expandRuns(before.ruleFormulaRuns({...query, maxRuns: 9}))!;
    expect(instances).toHaveLength(9);
    expect(instances.map(instance => instance.formulas[1].input)).toEqual(["=#REF!", "=A1", "=B1", "=#REF!", "=A2", "=B2", "=#REF!", "=A3", "=B3"]);
    for (const instance of instances) for (const [index, slot] of updated.formulaBindings!.entries()) {
      const b = slot.bindings.find(b => instance.cell.row >= b.range.start.row && instance.cell.row <= b.range.end.row
        && instance.cell.col >= b.range.start.col && instance.cell.col <= b.range.end.col)!;
      expect(instance.formulas[index].input).toBe(readStructuralFormulaBinding(b, instance.cell, createUnmeteredBudget()));
    }
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});


it.each(["row", "col"] as const)("reads whole %s runs with transform-free off-start anchors without expansion", axis => {
  const runtime = createWorkbookRuntime({rows: 100, cols: 26}, () => {});
  try {
    const document = JSON.parse(JSON.stringify(runtime.snapshot().document()));
    const range = axis === "row" ? area(0, 0, 0, 16383) : area(0, 1048575);
    document.sheets[sheetId].conditionalFormats = [{id: "r", priority: 0, ranges: [range], formulaAnchor: {row: 2, col: 4},
      condition: {type: "formula", formula: "=B2>0"}, format: {bold: true},
      formulaBindings: [{formula: "=B2>0", bindings: [{range, basis: {formula: "=B2>0", anchor: {row: 2, col: 4}, host, target: host}, transforms: []}]}]}];
    const loaded = loadWorkbookRuntime(document, {}, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {
      const before = loaded.runtime.snapshot();
      expect(before.document().sheets[sheetId].conditionalFormats).toHaveLength(1);
      const runs = before.serializationReadModel().ruleFormulaRuns({sheetId, ruleId: "r", family: "conditionalFormat", maxRuns: 2})!;
      expect(runs).toHaveLength(2);
      expect(runs.map(run => run.formulas)).toEqual([[{formula: "=B2>0", input: "=#REF!>0"}], [{formula: "=B2>0", input: "=#REF!>0"}]]);
      expect(loaded.runtime.snapshot()).toBe(before);
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});

it.each([undefined, 200000])("X7 partitions updated whole off-start operands at domain edges (reads=%s)", async maxCellReads => {
  const runtime = createWorkbookRuntime({rows: 100, cols: 26, calculationLimits: {maxCellReads}}, () => {});
  async function commit(command: WorkbookCommand) {expect((await runtime.execute(command)).status).toBe("committed");}
  try {
    await commit({kind: "conditionalFormat.create", sheetId, definition: {ranges: [area(0, 1048575, 2, 4)], formulaAnchor: {row: 0, col: 4},
      condition: {type: "cellValue", operator: "greaterThan", value: {kind: "formula", formula: "=E2"}}, format: {bold: true}}});
    await commit({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "delete", index: 2, count: 1});
    const rule = runtime.snapshot().document().sheets[sheetId].conditionalFormats![0];
    await commit({kind: "conditionalFormat.update", sheetId, ruleId: rule.id, definition: {ranges: rule.ranges, formulaAnchor: rule.formulaAnchor,
      condition: {type: "cellValue", operator: "between", value: {kind: "formula", formula: "=E2"}, value2: {kind: "formula", formula: "=B1"}}, format: {bold: true}}});
    const before = runtime.snapshot(), updated = before.document().sheets[sheetId].conditionalFormats![0];
    const runs = before.serializationReadModel().ruleFormulaRuns({sheetId, ruleId: rule.id, family: "conditionalFormat", maxRuns: 20})!;
    expect(runs).toHaveLength(8);
    const rows = [...Array.from({length: 51}, (_, i) => i), ...Array.from({length: 50}, (_, i) => 1048526 + i)];
    expect(rows).toHaveLength(101);
    for (const row of rows) for (let col = 2; col <= 4; col++) {
      const matches = runs.filter(run => row >= run.range.start.row && row <= run.range.end.row && col >= run.range.start.col && col <= run.range.end.col);
      expect(matches).toHaveLength(1);
      const run = matches[0];
      expect(run.formulas).toHaveLength(2);
      // Literal oracles expose both the left-domain tombstone and edge row.
      expect(translateFormulaReferences(run.formulas[0].input, row - run.range.start.row, col - run.range.start.col))
        .toBe(row === 1 || row >= 1048574 ? "=#REF!" : `=${["C", "D", "E"][col - 2]}${row + 2}`);
      expect(translateFormulaReferences(run.formulas[1].input, row - run.range.start.row, col - run.range.start.col)).toBe(col === 2 ? "=#REF!" : `=${col === 3 ? "A" : "B"}${row + 1}`);
      for (const [i, slot] of updated.formulaBindings!.entries()) {
        const binding = slot.bindings.find(b => row >= b.range.start.row && row <= b.range.end.row && col >= b.range.start.col && col <= b.range.end.col)!;
        expect(translateFormulaReferences(run.formulas[i].input, row - run.range.start.row, col - run.range.start.col))
          .toBe(readStructuralFormulaBinding(binding, {row, col}, createUnmeteredBudget()));
      }
    }
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});
