import {expect, it} from "vitest";
import {WorkbookRuntime} from "../WorkbookRuntime";
import {createRuleCellListReader} from "../create-rule-cell-list-reader";
import {createFormulaEnvironment} from "../formula-environment";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
import type {WorkbookCommand} from "../index";
const sheetId = "sheet-1", registry = createFormulaEnvironment([]);
const area = (row: number, col: number, last = row) => ({start: {row, col}, end: {row: last, col}});
async function commit(rt: WorkbookRuntime, command: WorkbookCommand) {
  expect((await rt.execute(command)).status).toBe("committed");
}
it.each(["=$H$1:$H$3", "=$H$1", "=$H:$H", "=$1:$1"])("resolves unbound absolute %s once for 10k pasted cells per pass", async formula => {
  const rt = new WorkbookRuntime({rows: 10000, cols: 10, calculationLimits: {maxFormulaEvaluations: 1}}, () => {});
  try {
    await commit(rt, {kind: "cells.write", sheetId, writes: [{row: 0, col: 7, input: "allowed"},
      ...Array.from({length: 10000}, (_, row) => ({row, col: 1, input: "allowed"}))]});
    await commit(rt, {kind: "dataValidation.create", sheetId, definition: {ranges: [area(0, 0, 9999)],
      condition: {kind: "list", source: {kind: "reference", formula}, formulaAnchor: {row: 0, col: 0}}, allowBlank: true, invalidBehavior: "reject"}});
    await commit(rt, {kind: "range.pasteSpecial", sources: [rt.snapshot().captureRange(sheetId, area(0, 1, 9999))], targetSheetId: sheetId,
      targetRange: area(0, 0, 9999), options: {mode: "values", operation: "none", transpose: false, skipBlanks: false}});
    expect(rt.snapshot().cells(sheetId, area(0, 0, 9999))).toHaveLength(10000);
    const limits = resolveCalculationLimits({maxFormulaEvaluations: 2}), budget = createCalculationBudget(limits);
    const state = rt.read().state, rules = state.document.sheets[sheetId].dataValidationRules!;
    expect(rules).toHaveLength(1); expect(rules[0].formulaBindings).toBeUndefined();
    const list = createRuleCellListReader(state, registry, limits, budget);
    for (let row = 0; row < 10000; row++) expect(list(rules[0], sheetId, {row, col: 0})).toEqual({values: ["allowed"]});
    expect(limits.maxFormulaEvaluations - budget.remaining("maxFormulaEvaluations")).toBe(1);
    const next = createRuleCellListReader(state, registry, limits, budget);
    expect(next(rules[0], sheetId, {row: 0, col: 0})).toEqual({values: ["allowed"]});
    expect(limits.maxFormulaEvaluations - budget.remaining("maxFormulaEvaluations")).toBe(2);
    expect(() => createRuleCellListReader(state, registry, limits, budget)(rules[0], sheetId, {row: 0, col: 0}))
      .toThrow("Calculation limit exceeded: maxFormulaEvaluations");
  } finally {rt.dispose();}
});
it.each([
  {formula: "=$H1:$H3", expected: [{values: ["a", "b", "c"]}, {values: ["b", "c", "d"]}, {values: ["c", "d", "e"]}]},
  {formula: "=H$1:H$3", expected: [{values: ["a", "b", "c"]}, {values: ["a", "b", "c"]}, {values: ["a", "b", "c"]}]},
  {formula: "=$H:H", expected: [{values: ["a", "b", "c", "d", "e"]}, {values: ["a", "b", "c", "d", "e"]}, {values: ["a", "b", "c", "d", "e"]}]},
  {formula: "=$1:1", expected: [{values: ["a"]}, {values: ["a", "b"]}, {values: ["a", "b", "c"]}]},
])("resolves mixed $formula per cell", async ({formula, expected}) => {
  const rt = new WorkbookRuntime({rows: 10, cols: 10}, () => {});
  try {
    await commit(rt, {kind: "cells.write", sheetId, writes: ["a", "b", "c", "d", "e"].map((input, row) => ({row, col: 7, input}))});
    await commit(rt, {kind: "dataValidation.create", sheetId, definition: {ranges: [area(0, 0, 2)],
      condition: {kind: "list", source: {kind: "reference", formula}, formulaAnchor: {row: 0, col: 0}}, allowBlank: true, invalidBehavior: "reject"}});
    const limits = resolveCalculationLimits(), budget = createCalculationBudget(limits), state = rt.read().state;
    const rules = state.document.sheets[sheetId].dataValidationRules!; expect(rules).toHaveLength(1);
    const list = createRuleCellListReader(state, registry, limits, budget);
    const results = [0, 1, 2].map(row => list(rules[0], sheetId, {row, col: 0}));
    expect(results).toEqual(expected);
    expect(limits.maxFormulaEvaluations - budget.remaining("maxFormulaEvaluations")).toBe(3);
  } finally {rt.dispose();}
});
it("resolves diverged bound references per cell", async () => {
  const rt = new WorkbookRuntime({rows: 10, cols: 10}, () => {});
  try {
    await commit(rt, {kind: "cells.write", sheetId, writes: ["a", "b", "c", "d", "e"].map((input, row) => ({row, col: 7, input}))});
    await commit(rt, {kind: "dataValidation.create", sheetId, definition: {ranges: [area(0, 0, 2)],
      condition: {kind: "list", source: {kind: "reference", formula: "=H1:H3"}, formulaAnchor: {row: 0, col: 0}}, allowBlank: true, invalidBehavior: "reject"}});
    await commit(rt, {kind: "range.shiftCells", sheetId, axis: "row", operation: "insert", range: area(1, 0)});
    const limits = resolveCalculationLimits(), budget = createCalculationBudget(limits), state = rt.read().state;
    const rules = state.document.sheets[sheetId].dataValidationRules!; expect(rules).toHaveLength(1); expect(rules[0].formulaBindings).toHaveLength(1);
    const list = createRuleCellListReader(state, registry, limits, budget);
    expect([0, 1, 2, 3].map(row => list(rules[0], sheetId, {row, col: 0}))).toEqual([
      {values: ["a", "b", "c"]}, {values: ["b", "c", "d"]}, {values: ["b", "c", "d"]}, {values: ["c", "d", "e"]},
    ]);
    expect(limits.maxFormulaEvaluations - budget.remaining("maxFormulaEvaluations")).toBe(4);
  } finally {rt.dispose();}
});
it("keeps bound absolute references on per-cell resolution", async () => {
  const rt = new WorkbookRuntime({rows: 10, cols: 10}, () => {});
  try {
    await commit(rt, {kind: "cells.write", sheetId, writes: [{row: 0, col: 7, input: "allowed"}]});
    await commit(rt, {kind: "dataValidation.create", sheetId, definition: {ranges: [area(0, 0)],
      condition: {kind: "list", source: {kind: "reference", formula: "=$H$1:$H$3"}, formulaAnchor: {row: 0, col: 0}}, allowBlank: true, invalidBehavior: "reject"}});
    await commit(rt, {kind: "range.fill", sheetId, range: area(0, 0, 2), options: {kind: "copy", direction: "down"}});
    const limits = resolveCalculationLimits(), budget = createCalculationBudget(limits), state = rt.read().state;
    const rules = state.document.sheets[sheetId].dataValidationRules!; expect(rules).toHaveLength(2);
    expect(rules[1].formulaBindings).toHaveLength(1);
    const list = createRuleCellListReader(state, registry, limits, budget);
    expect([1, 2].map(row => list(rules[1], sheetId, {row, col: 0}))).toEqual([{values: ["allowed"]}, {values: ["allowed"]}]);
    expect(limits.maxFormulaEvaluations - budget.remaining("maxFormulaEvaluations")).toBe(2);
  } finally {rt.dispose();}
});
it("separates absolute resolution by host sheet within a pass", async () => {
  const rt = new WorkbookRuntime({rows: 10, cols: 10}, () => {});
  try {
    await commit(rt, {kind: "sheet.create", name: "Other"});
    await commit(rt, {kind: "cells.write", sheetId, writes: [{row: 0, col: 7, input: "first"}]});
    await commit(rt, {kind: "cells.write", sheetId: "sheet-2", writes: [{row: 0, col: 7, input: "second"}]});
    await commit(rt, {kind: "dataValidation.create", sheetId, definition: {ranges: [area(0, 0)],
      condition: {kind: "list", source: {kind: "reference", formula: "=$H$1:$H$3"}, formulaAnchor: {row: 0, col: 0}}, allowBlank: true, invalidBehavior: "reject"}});
    const limits = resolveCalculationLimits(), budget = createCalculationBudget(limits), state = rt.read().state;
    const rules = state.document.sheets[sheetId].dataValidationRules!; expect(rules).toHaveLength(1);
    const list = createRuleCellListReader(state, registry, limits, budget);
    expect(list(rules[0], sheetId, {row: 0, col: 0})).toEqual({values: ["first"]});
    expect(list(rules[0], "sheet-2", {row: 0, col: 0})).toEqual({values: ["second"]});
    expect(list(rules[0], sheetId, {row: 0, col: 0})).toEqual({values: ["first"]});
    expect(limits.maxFormulaEvaluations - budget.remaining("maxFormulaEvaluations")).toBe(2);
  } finally {rt.dispose();}
});

it("validates two sheets against distinct areas in a single write pass", async () => {
  const rt = new WorkbookRuntime({rows: 10, cols: 10}, () => {});
  try {
    await commit(rt, {kind: "sheet.create", name: "Other"});
    for (const [host, input] of [[sheetId, "first"], ["sheet-2", "second"]] as const) {
      await commit(rt, {kind: "cells.write", sheetId: host, writes: [{row: 0, col: 7, input}]});
      await commit(rt, {kind: "dataValidation.create", sheetId: host, definition: {ranges: [area(0, 0)],
        condition: {kind: "list", source: {kind: "reference", formula: "=$H$1:$H$3"}, formulaAnchor: {row: 0, col: 0}}, allowBlank: true, invalidBehavior: "reject"}});
      expect(rt.snapshot().sheet(host).dataValidationRules).toHaveLength(1);
    }
    await commit(rt, {kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "first"}]},
      {kind: "cells.write", sheetId: "sheet-2", writes: [{row: 0, col: 0, input: "second"}]},
    ]});
    expect(rt.snapshot().cell(sheetId, {row: 0, col: 0})?.value).toBe("first");
    expect(rt.snapshot().cell("sheet-2", {row: 0, col: 0})?.value).toBe("second");
    expect(rt.snapshot().dataValidation(sheetId, {row: 0, col: 0})?.list).toEqual({values: ["first"]});
    expect(rt.snapshot().dataValidation("sheet-2", {row: 0, col: 0})?.list).toEqual({values: ["second"]});
    const before = rt.snapshot();
    const result = await rt.execute({kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "first"}]},
      {kind: "cells.write", sheetId: "sheet-2", writes: [{row: 0, col: 0, input: "first"}]},
    ]});
    expect(result).toMatchObject({status: "rejected", code: "dataValidation", validation: [
      {sheetId: "sheet-2", row: 0, col: 0, allowedValues: ["second"]},
    ]});
    if (result.status !== "rejected") throw Error("Expected rejection");
    expect(result.validation).toHaveLength(1);
    expect(rt.snapshot()).toBe(before);
  } finally {rt.dispose();}
});
