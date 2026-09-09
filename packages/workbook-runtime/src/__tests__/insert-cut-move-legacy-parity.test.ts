import {readStructuralFormulaBinding} from "../features/structural-formula-bindings";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
import {createFormulaFunctionRegistry} from "@msheet/formula-language";
import {expect, it, vi} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime, type WorkbookCommand} from "../index";
import {FORMULA_FUNCTION_PACK as aggregates} from "@msheet/formula-pack-aggregates";
const sheetId = "sheet-1";
async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const before = runtime.snapshot(), result = await runtime.execute(command);
  expect(result.status, JSON.stringify(result)).toBe("committed");
  if (result.status !== "committed") throw Error(JSON.stringify(result));
  const after = runtime.snapshot();
  expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(before.document());
  expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(after.document());
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after.document())), {formulaFunctionPacks: [aggregates]}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
  try {expect(loaded.runtime.snapshot().document()).toEqual(after.document());} finally {loaded.runtime.dispose();}
  return result;
}
const range = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
const create = (rows = 10, cols = 10) => createWorkbookRuntime({rows, cols, formulaFunctionPacks: [aggregates]}, () => {});
const insertMove = (sourceSheetId: string, targetSheetId: string, shift: "down" | "right", sourceRange = range(0, 0), targetStart = {row: 4, col: 4}): WorkbookCommand =>
  ({kind: "range.move", sourceSheetId, targetSheetId, sourceRange, targetStart, targetPlacement: {kind: "insertCells", shift}});
async function edit(runtime: WorkbookRuntime, sheetId: string, row: number, col: number, input: string) {
  await commit(runtime, {kind: "cells.edit", sheetId, row, col, input});
}
it.each([
  {scope: "same", shift: "down", shifted: "E6"},
  {scope: "same", shift: "right", shifted: "F5"},
  {scope: "cross", shift: "down", shifted: "E6"},
  {scope: "cross", shift: "right", shifted: "F5"},
] as const)("$scope-sheet shift $shift applies the structural transform before the cut transform", async ({scope, shift, shifted}) => {
  const runtime = create(), sourceSheetId = sheetId;
  try {
    await commit(runtime, {kind: "sheet.rename", sheetId: sourceSheetId, name: "Inputs"});
    const targetSheetId = scope === "same" ? sourceSheetId : "sheet-2";
    if (scope === "cross") await commit(runtime, {kind: "sheet.create", name: "Report"});
    const targetQualifier = scope === "cross" ? "Report!" : "";
    await edit(runtime, sourceSheetId, 0, 0, `=A1+${targetQualifier}E5`);
    await edit(runtime, sourceSheetId, 8, 8, `=A1+${targetQualifier}E5`);
    await edit(runtime, targetSheetId, 4, 4, "lane");
    await commit(runtime, insertMove(sourceSheetId, targetSheetId, shift));
    expect(runtime.snapshot().cell(sourceSheetId, {row: 0, col: 0})).toBeUndefined();
    expect(runtime.snapshot().cell(targetSheetId, {row: 4, col: 4})?.input).toBe(`=E5+${targetQualifier}${shifted}`);
    expect(runtime.snapshot().cell(sourceSheetId, {row: 8, col: 8})?.input).toBe(`=${targetQualifier}E5+${targetQualifier}${shifted}`);
    expect(runtime.snapshot().cell(targetSheetId, shift === "down" ? {row: 5, col: 4} : {row: 4, col: 5})?.input).toBe("lane");
  } finally {runtime.dispose();}
});
it("expands repeated-qualified partial-lane ranges in surviving and detached formulas", async () => {
  const runtime = create();
  try {
    await commit(runtime, {kind: "sheet.rename", sheetId, name: "Inputs"});
    await commit(runtime, {kind: "sheet.create", name: "Target Sheet"});
    const formula = "=SUM('Target Sheet'!D5:'TARGET SHEET'!F7)";
    await edit(runtime, sheetId, 0, 0, formula); await edit(runtime, sheetId, 8, 8, formula);
    await commit(runtime, insertMove(sheetId, "sheet-2", "down"));
    const expected = "=SUM('Target Sheet'!D5:'TARGET SHEET'!F8)";
    expect(runtime.snapshot().cell("sheet-2", {row: 4, col: 4})?.input).toBe(expected);
    expect(runtime.snapshot().cell(sheetId, {row: 8, col: 8})?.input).toBe(expected);
  } finally {runtime.dispose();}
});
it("transforms detached cell, range hyperlink, CF, and DV references before placement", async () => {
  const runtime = create();
  try {
    await edit(runtime, sheetId, 0, 0, "=A1+E5");
    await commit(runtime, {kind: "cells.annotate", sheetId, writes: [{row: 0, col: 0, hyperlink: {kind: "range", sheetId, range: range(4, 4)}}]});
    await commit(runtime, {kind: "conditionalFormat.create", sheetId, definition: {ranges: [range(0, 0)],
      condition: {type: "formula", formula: "=A1+E5>0"}, format: {bold: true}}});
    await commit(runtime, {kind: "dataValidation.create", sheetId, definition: {ranges: [range(0, 0)], allowBlank: true, invalidBehavior: "warn",
      condition: {kind: "customFormula", formula: "=A1+E5>0", formulaAnchor: {row: 0, col: 0}}}});
    await commit(runtime, insertMove(sheetId, sheetId, "down"));
    expect(runtime.snapshot().cell(sheetId, {row: 4, col: 4})).toMatchObject({input: "=E5+E6",
      hyperlink: {kind: "range", sheetId, range: range(5, 4)}});
    const formats = runtime.snapshot().document().sheets[sheetId].conditionalFormats!;
    const validation = runtime.snapshot().document().sheets[sheetId].dataValidationRules!;
    for (const rules of [formats, validation]) {
      const rule = rules.find(rule => rule.ranges.some(range => range.start.row === 4 && range.start.col === 4));
      expect(rule).toMatchObject({ranges: [range(4, 4)]});
      const binding = rule?.formulaBindings?.[0]?.bindings[0];
      expect(binding).toBeDefined(); if (!binding) throw Error("Expected moved formula binding");
      expect(readStructuralFormulaBinding(binding, {row: 4, col: 4}, createCalculationBudget(resolveCalculationLimits()),
        createFormulaFunctionRegistry([aggregates], {includeDefaultPacks: false}))).toBe("=E5+E6>0");
    }
  } finally {runtime.dispose();}
});
it("validates a moved range-list rule against the populated final target batch", async () => {
  const runtime = create(12, 12), targetSheetId = "sheet-2";
  try {
    await commit(runtime, {kind: "sheet.rename", sheetId, name: "Inputs"});
    await commit(runtime, {kind: "sheet.create", name: "Report"});
    const values = [["Allowed", "Allowed"], ["Allowed", "Invalid"], ["Other", "Other"]];
    for (const [row, entries] of values.entries()) for (const [col, input] of entries.entries()) await edit(runtime, sheetId, row, col, input);
    await commit(runtime, {kind: "dataValidation.create", sheetId, definition: {ranges: [range(0, 0, 2, 1)], allowBlank: true, invalidBehavior: "warn",
      condition: {kind: "list", source: {kind: "range", sheetId, range: range(1, 0, 2, 0)}}}});
    const result = await commit(runtime, insertMove(sheetId, targetSheetId, "down", range(0, 0, 2, 1)));
    const rules = runtime.snapshot().sheet(targetSheetId).dataValidationRules!;
    expect(rules).toHaveLength(1);
    expect(result.validation).toEqual([{sheetId: targetSheetId, row: 5, col: 5, ruleId: rules[0].id,
      behavior: "warn", constraint: "list", allowedValues: ["Allowed", "Other"]}]);
    expect(rules).toEqual(expect.arrayContaining([expect.objectContaining({condition: {kind: "list", source: {
      kind: "range", sheetId: targetSheetId, range: range(5, 4, 6, 4)}}})]));
  } finally {runtime.dispose();}
});
it("rejects invalid placement, a same-sheet source in the full lane, and a target table split", async () => {
  async function reject(runtime: WorkbookRuntime, command: WorkbookCommand, code: string) {
    const before = runtime.snapshot(), notify = vi.fn(), unsubscribe = runtime.subscribe(notify);
    try {
      expect(await runtime.execute(command)).toMatchObject({status: "rejected", code});
      expect(runtime.snapshot()).toBe(before); expect(notify).not.toHaveBeenCalled();
    } finally {unsubscribe();}
  }
  const invalid = create(8, 8), overlap = create(8, 8), table = create(8, 8);
  try {
    await edit(invalid, sheetId, 0, 0, "source");
    await reject(invalid, {...insertMove(sheetId, sheetId, "down"), targetPlacement: {kind: "insertCells", shift: "up"}} as unknown as WorkbookCommand, "invalidRangeMove");
    await edit(overlap, sheetId, 6, 4, "source");
    await reject(overlap, insertMove(sheetId, sheetId, "down", range(6, 4), {row: 2, col: 4}), "sourceIntersectsInsertLane");
    await edit(table, sheetId, 0, 0, "source"); await edit(table, sheetId, 2, 4, "Header"); await edit(table, sheetId, 3, 4, "1");
    await commit(table, {kind: "table.create", sheetId, ...range(2, 4, 3, 4), hasHeaders: true});
    await reject(table, insertMove(sheetId, sheetId, "right", range(0, 0), {row: 2, col: 4}), "invalidCellShift");
  } finally {invalid.dispose(); overlap.dispose(); table.dispose();}
});
