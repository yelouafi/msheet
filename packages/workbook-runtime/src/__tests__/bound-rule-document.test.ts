import { readStructuralFormulaBinding } from "../features/structural-formula-bindings";
import { prepareCalculatedState } from "../prepare-calculated-state";
import { createFormulaEnvironment } from "../formula-environment";
import { expect, it } from "vitest";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { loadWorkbookRuntime } from "../index";
import { prepareStructuralWorkbookBase } from "../prepare-structural-workbook-base";
import { exportWorkbookDocument } from "../export-workbook-document";
import { ownData } from "../internal/owned-data";
import { createCommandBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = () => createCommandBudget(resolveCalculationLimits());

async function saved(formula = "=B6>3", withReferenceSheet = false) {
  const runtime = new WorkbookRuntime({rows: 30, cols: 10}, () => {});
  if (withReferenceSheet) {
    await runtime.execute({kind: "sheet.create", name: "Other"});
    await runtime.execute({kind: "cells.write", sheetId: "sheet-2", writes: [{row: 0, col: 0, input: "Value"}, {row: 1, col: 0, input: "8"},
      {row: 0, col: 1, input: "OtherValue"}, {row: 1, col: 1, input: "2"}]});
    await runtime.execute({kind: "table.create", sheetId: "sheet-2", name: "GoneTable", start: {row: 0, col: 0}, end: {row: 1, col: 1}});
  }
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 15, col: 1, input: "8"}, {row: 16, col: 1, input: "0"}]});
  if (formula.includes("Book!")) {
    await runtime.execute({kind: "workbook.setSettings", settings: {workbookName: "Book"}});
    await runtime.execute({kind: "name.setRange", name: "Limit", sheetId: "sheet-1", start: {row: 15, col: 1}});
  }
  await runtime.execute({kind: "conditionalFormat.create", sheetId: "sheet-1", definition: {
    ranges: [{start: {row: 0, col: 0}, end: {row: 14, col: 0}}], condition: {type: "formula", formula}, format: {bold: true},
  }});
  await runtime.execute({kind: "dataValidation.create", sheetId: "sheet-1", definition: {
    ranges: [{start: {row: 0, col: 0}, end: {row: 14, col: 0}}], condition: {kind: "customFormula", formula, formulaAnchor: {row: 0, col: 0}},
    allowBlank: false, invalidBehavior: "reject",
  }});
  const state = runtime.read().state;
  const prepared = prepareStructuralWorkbookBase(state.document, "sheet-1", "row", "insert", 5, 1, budget());
  const settled = prepareCalculatedState(ownData({...state, document: prepared.document}), prepared.changes,
    createFormulaEnvironment([]), resolveCalculationLimits(), budget());
  if (settled.status !== "prepared") throw new Error(JSON.stringify(settled));
  return JSON.parse(JSON.stringify(exportWorkbookDocument(settled.state, budget())));
}

it("loads and re-exports structurally bound rules and uses them for formatting and writes", async () => {
  const input = await saved(), loaded = loadWorkbookRuntime(input, {}, () => {});
  if (loaded.status !== "loaded") throw new Error(JSON.stringify(loaded));
  const runtime = loaded.runtime, point = {row: 11, col: 0};
  expect(runtime.snapshot().format("sheet-1", point)).toMatchObject({format: {bold: true}});
  expect(runtime.snapshot().document().sheets["sheet-1"].dataValidationRules).toEqual(input.sheets["sheet-1"].dataValidationRules);
  expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{...point, input: "1"}]})).status).toBe("committed");
  expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 10, col: 0, input: "1"}]})).status).toBe("rejected");
  const reload = loadWorkbookRuntime(runtime.snapshot().document(), {}, () => {});
  expect(reload.status).toBe("loaded");
});

it("rejects missing slots and forged binding hosts at the public load boundary", async () => {
  const input = await saved(); input.sheets["sheet-1"].dataValidationRules[0].formulaBindings = [];
  expect(loadWorkbookRuntime(input, {}, () => {}).status).toBe("rejected");
  const forged = await saved(); forged.sheets["sheet-1"].conditionalFormats[0].formulaBindings[0].bindings[0].basis.host.id = "wrong";
  expect(loadWorkbookRuntime(forged, {}, () => {}).status).toBe("rejected");
});


it("renames loaded binding programs through the public command and restores them exactly", async () => {
  const loaded = loadWorkbookRuntime(await saved("=Sheet1!B6>3"), {}, () => {});
  if (loaded.status !== "loaded") throw new Error(JSON.stringify(loaded));
  const runtime = loaded.runtime, before = runtime.snapshot();
  const renamed = await runtime.execute({kind: "sheet.rename", sheetId: "sheet-1", name: "New Data"});
  expect(renamed.status).toBe("committed"); if (renamed.status !== "committed") throw new Error(JSON.stringify(renamed));
  const point = {row: 11, col: 0};
  expect(runtime.snapshot().format("sheet-1", point)).toMatchObject({format: {bold: true}});
  expect(runtime.snapshot().sheet("sheet-1").conditionalFormats?.[0].condition)
    .toEqual({type: "formula", formula: "='New Data'!B7>3"});
  const replay = loadWorkbookRuntime(runtime.snapshot().document(), {}, () => {});
  if (replay.status !== "loaded") throw new Error(JSON.stringify(replay));
  expect(replay.runtime.snapshot().format("sheet-1", point)).toMatchObject({format: {bold: true}});
  expect((await replay.runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{...point, input: "1"}]})).status).toBe("committed");
  expect((await runtime.restore(renamed.commit.history, "undo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(before.document());
});

it("clears bound rule coverage through the public command and preserves retained formulas on reload and undo", async () => {
  const loaded = loadWorkbookRuntime(await saved(), {}, () => {});
  if (loaded.status !== "loaded") throw new Error(JSON.stringify(loaded));
  const runtime = loaded.runtime, before = runtime.snapshot();
  const cleared = await runtime.execute({kind: "conditionalFormat.clearRanges", sheetId: "sheet-1",
    ranges: [{start: {row: 0, col: 0}, end: {row: 10, col: 0}}]});
  expect(cleared.status).toBe("committed"); if (cleared.status !== "committed") throw new Error(JSON.stringify(cleared));
  const after = runtime.snapshot(), rule = after.document().sheets["sheet-1"].conditionalFormats![0];
  expect(rule.ranges).toEqual([{start: {row: 11, col: 0}, end: {row: 15, col: 0}}]);
  expect(rule.formulaBindings![0].bindings).toHaveLength(1);
  expect(rule.formulaBindings![0].bindings.every(binding => binding.range.start.row >= 11)).toBe(true);
  expect(after.format("sheet-1", {row: 11, col: 0})).toMatchObject({format: {bold: true}});
  const replay = loadWorkbookRuntime(after.document(), {}, () => {});
  if (replay.status !== "loaded") throw new Error(JSON.stringify(replay));
  expect(replay.runtime.snapshot().format("sheet-1", {row: 11, col: 0})).toMatchObject({format: {bold: true}});
  expect((await runtime.restore(cleared.commit.history, "undo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(before.document());
});

it("preserves bindings across presentation and validation-policy updates", async () => {
  const loaded = loadWorkbookRuntime(await saved(), {}, () => {});
  if (loaded.status !== "loaded") throw new Error(JSON.stringify(loaded));
  const runtime = loaded.runtime, document = runtime.snapshot().document(), sheet = document.sheets["sheet-1"];
  const cf = sheet.conditionalFormats![0], dv = sheet.dataValidationRules![0];
  const cfDefinition = {ranges: cf.ranges, condition: cf.condition, formulaAnchor: cf.formulaAnchor, format: {bold: true, italic: true}};
  const styled = await runtime.execute({kind: "conditionalFormat.update", sheetId: "sheet-1", ruleId: cf.id, definition: cfDefinition});
  expect(styled.status).toBe("committed");
  expect(runtime.snapshot().document().sheets["sheet-1"].conditionalFormats![0].formulaBindings).toEqual(cf.formulaBindings);
  expect(runtime.snapshot().format("sheet-1", {row: 11, col: 0})).toMatchObject({format: {bold: true, italic: true}});
  expect((await runtime.execute({kind: "conditionalFormat.update", sheetId: "sheet-1", ruleId: cf.id, definition: cfDefinition})).status).toBe("unchanged");
  const dvDefinition = {ranges: dv.ranges, condition: dv.condition, allowBlank: dv.allowBlank, invalidBehavior: "warn" as const};
  expect((await runtime.execute({kind: "dataValidation.update", sheetId: "sheet-1", ruleId: dv.id, definition: dvDefinition})).status).toBe("committed");
  expect(runtime.snapshot().document().sheets["sheet-1"].dataValidationRules![0].formulaBindings).toEqual(dv.formulaBindings);
  expect((await runtime.execute({kind: "dataValidation.update", sheetId: "sheet-1", ruleId: dv.id, definition: dvDefinition})).status).toBe("unchanged");
  const accepted = await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 11, col: 0, input: "1"}]});
  expect(accepted.status).toBe("committed"); expect(accepted.validation).toBeUndefined();
  expect(loadWorkbookRuntime(runtime.snapshot().document(), {}, () => {}).status).toBe("loaded");
});


it("leaves loaded CF and DV programs in place with unchanged coverage", async () => {
  const loaded = loadWorkbookRuntime(await saved(), {}, () => {});
  if (loaded.status !== "loaded") throw new Error(JSON.stringify(loaded));
  const runtime = loaded.runtime;
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 10, col: 2, input: "1"}, {row: 11, col: 2, input: "3"}, {row: 12, col: 2, input: "2"},
  ]});
  const before = runtime.snapshot();
  const sorted = await runtime.execute({kind: "range.sort", sheetId: "sheet-1", hasHeaders: false,
    range: {start: {row: 10, col: 0}, end: {row: 12, col: 2}}, keys: [{kind: "value", col: 2, order: "desc"}]});
  expect(sorted.status).toBe("committed"); if (sorted.status !== "committed") throw new Error(JSON.stringify(sorted));
  const sheet = runtime.snapshot().document().sheets["sheet-1"];
  expect(sheet.dataValidationRules).toBe(before.document().sheets["sheet-1"].dataValidationRules);
  expect(sheet.dataValidationRules).toHaveLength(1);
  expect(sheet.conditionalFormats).toBe(before.document().sheets["sheet-1"].conditionalFormats);
  expect(sheet.conditionalFormats).toHaveLength(1);
  for (const rule of [sheet.conditionalFormats![0], sheet.dataValidationRules![0]]) {
    const binding = rule.formulaBindings![0].bindings.find(item => item.range.start.row <= 10 && item.range.end.row >= 10
      && item.range.start.col === 0)!;
    expect(readStructuralFormulaBinding(binding, {row: 10, col: 0}, budget())).toBe("=B16>3");
  }
  const replay = loadWorkbookRuntime(runtime.snapshot().document(), {}, () => {});
  if (replay.status !== "loaded") throw new Error(JSON.stringify(replay));
  expect(() => replay.runtime.snapshot().format("sheet-1", {row: 10, col: 0})).not.toThrow();
  expect((await runtime.restore(sorted.commit.history, "undo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(before.document());
});


it("deletes referenced sheets and tables from loaded programs without reconnecting reused names", async () => {
  const loaded = loadWorkbookRuntime(await saved("=Other!$A$2+GoneTable[Value]>3", true), {}, () => {});
  if (loaded.status !== "loaded") throw new Error(JSON.stringify(loaded));
  const runtime = loaded.runtime, before = runtime.snapshot(), point = {row: 11, col: 0};
  expect(before.format("sheet-1", point)).toMatchObject({format: {bold: true}});
  const removed = await runtime.execute({kind: "sheet.delete", sheetId: "sheet-2"});
  expect(removed.status).toBe("committed"); if (removed.status !== "committed") throw new Error(JSON.stringify(removed));
  const after = runtime.snapshot();
  expect(after.format("sheet-1", point).format?.bold).not.toBe(true);
  const replay = loadWorkbookRuntime(after.document(), {}, () => {});
  if (replay.status !== "loaded") throw new Error(JSON.stringify(replay));
  expect((await replay.runtime.execute({kind: "sheet.create", name: "Other"})).status).toBe("committed");
  const sheetId = replay.runtime.snapshot().document().sheetOrder[1];
  await replay.runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Value"}, {row: 1, col: 0, input: "8"}]});
  expect((await replay.runtime.execute({kind: "table.create", sheetId, name: "GoneTable", start: {row: 0, col: 0}, end: {row: 1, col: 0}})).status).toBe("committed");
  expect(replay.runtime.snapshot().format("sheet-1", point).format?.bold).not.toBe(true);
  expect((await runtime.restore(removed.commit.history, "undo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(before.document());
});

it("renames structured table references inside loaded programs and restores them exactly", async () => {
  const loaded = loadWorkbookRuntime(await saved("=GoneTable[Value]>3", true), {}, () => {});
  if (loaded.status !== "loaded") throw new Error(JSON.stringify(loaded));
  const runtime = loaded.runtime, before = runtime.snapshot(), point = {row: 11, col: 0};
  const tableId = Object.keys(before.document().tables)[0];
  const renamed = await runtime.execute({kind: "table.rename", tableId, name: "RenamedTable"});
  expect(renamed.status).toBe("committed"); if (renamed.status !== "committed") throw new Error(JSON.stringify(renamed));
  expect(runtime.snapshot().format("sheet-1", point)).toMatchObject({format: {bold: true}});
  expect(runtime.snapshot().sheet("sheet-1").conditionalFormats?.[0].condition)
    .toEqual({type: "formula", formula: "=RenamedTable[Value]>3"});
  const replay = loadWorkbookRuntime(runtime.snapshot().document(), {}, () => {});
  if (replay.status !== "loaded") throw new Error(JSON.stringify(replay));
  expect(replay.runtime.snapshot().format("sheet-1", point)).toMatchObject({format: {bold: true}});
  const accepted = await replay.runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{...point, input: "1"}]});
  expect(accepted.status).toBe("committed"); expect(accepted.validation).toBeUndefined();
  expect((await runtime.restore(renamed.commit.history, "undo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(before.document());
});


it("applies simultaneous table-header renames to loaded rule programs once", async () => {
  const loaded = loadWorkbookRuntime(await saved("=GoneTable[Value]>GoneTable[OtherValue]", true), {}, () => {});
  if (loaded.status !== "loaded") throw new Error(JSON.stringify(loaded));
  const runtime = loaded.runtime, before = runtime.snapshot(), point = {row: 11, col: 0};
  const renamed = await runtime.execute({kind: "cells.write", sheetId: "sheet-2", writes: [
    {row: 0, col: 0, input: "OtherValue"}, {row: 0, col: 1, input: "Value"},
  ]});
  expect(renamed.status).toBe("committed"); if (renamed.status !== "committed") throw new Error(JSON.stringify(renamed));
  expect(runtime.snapshot().format("sheet-1", point)).toMatchObject({format: {bold: true}});
  const replay = loadWorkbookRuntime(runtime.snapshot().document(), {}, () => {});
  if (replay.status !== "loaded") throw new Error(JSON.stringify(replay));
  expect(replay.runtime.snapshot().format("sheet-1", point)).toMatchObject({format: {bold: true}});
  const accepted = await replay.runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{...point, input: "1"}]});
  expect(accepted.status).toBe("committed"); expect(accepted.validation).toBeUndefined();
  expect((await runtime.restore(renamed.commit.history, "undo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(before.document());
});

it.each(["table", "column"] as const)("invalidates bound references when removing a %s and restores exact history", async kind => {
  const loaded = loadWorkbookRuntime(await saved("=GoneTable[OtherValue]>0", true), {}, () => {});
  if (loaded.status !== "loaded") throw new Error(JSON.stringify(loaded));
  const runtime = loaded.runtime, before = runtime.snapshot(), point = {row: 11, col: 0};
  const tableId = Object.keys(before.document().tables)[0];
  expect(before.format("sheet-1", point)).toMatchObject({format: {bold: true}});
  const removed = await runtime.execute(kind === "table" ? {kind: "table.delete", tableIds: [tableId]}
    : {kind: "table.resizeColumns", tableId, columns: 1, totalsContentPolicy: "replace"});
  expect(removed.status).toBe("committed"); if (removed.status !== "committed") throw new Error(JSON.stringify(removed));
  const after = runtime.snapshot();
  expect(after.format("sheet-1", point).format?.bold).not.toBe(true);
  const rules = after.document().sheets["sheet-1"].dataValidationRules!;
  expect(rules).toHaveLength(1);
  // The preceding uniform structural edit now collapses the constant rule.
  expect(rules[0].formulaBindings).toBeUndefined();
  expect(rules[0].condition).toEqual({kind: "customFormula", formula: "=#REF!>0", formulaAnchor: {row: 0, col: 0}});
  const replay = loadWorkbookRuntime(after.document(), {}, () => {});
  if (replay.status !== "loaded") throw new Error(JSON.stringify(replay));
  expect(replay.runtime.snapshot().format("sheet-1", point).format?.bold).not.toBe(true);
  expect((await runtime.restore(removed.commit.history, "undo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(before.document());
});


it("renames workbook qualifiers in loaded rule programs and preserves undo/reload", async () => {
  const loaded = loadWorkbookRuntime(await saved("=Book!Limit>3"), {}, () => {});
  if (loaded.status !== "loaded") throw new Error(JSON.stringify(loaded));
  const runtime = loaded.runtime, before = runtime.snapshot(), point = {row: 11, col: 0};
  expect(before.format("sheet-1", point)).toMatchObject({format: {bold: true}});
  const renamed = await runtime.execute({kind: "workbook.setSettings", settings: {workbookName: "New Book"}});
  expect(renamed.status).toBe("committed"); if (renamed.status !== "committed") throw new Error(JSON.stringify(renamed));
  expect(runtime.snapshot().format("sheet-1", point)).toMatchObject({format: {bold: true}});
  expect(runtime.snapshot().sheet("sheet-1").conditionalFormats?.[0].condition)
    .toEqual({type: "formula", formula: "='New Book'!Limit>3"});
  const replay = loadWorkbookRuntime(runtime.snapshot().document(), {}, () => {});
  if (replay.status !== "loaded") throw new Error(JSON.stringify(replay));
  expect(replay.runtime.snapshot().format("sheet-1", point)).toMatchObject({format: {bold: true}});
  const accepted = await replay.runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{...point, input: "1"}]});
  expect(accepted.status).toBe("committed"); expect(accepted.validation).toBeUndefined();
  expect((await runtime.restore(renamed.commit.history, "undo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(before.document());
});

it("retains unchanged slots and creates only new operand programs when rule conditions change", async () => {
  const loaded = loadWorkbookRuntime(await saved(), {}, () => {});
  if (loaded.status !== "loaded") throw new Error(JSON.stringify(loaded));
  const runtime = loaded.runtime, point = {row: 11, col: 0};
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{...point, input: "1"}]});
  const before = runtime.snapshot().document().sheets["sheet-1"], cf = before.conditionalFormats![0], dv = before.dataValidationRules![0];
  expect(cf.condition).toEqual({type: "formula", formula: "=B7>3"});
  expect(dv.condition).toMatchObject({kind: "customFormula", formula: "=B7>3"});
  expect((await runtime.execute({kind: "conditionalFormat.update", sheetId: "sheet-1", ruleId: cf.id, definition: {
    ranges: cf.ranges, formulaAnchor: cf.formulaAnchor, format: cf.format,
    condition: {type: "cellValue", operator: "between", value: {kind: "formula", formula: "=B7>3"}, value2: {kind: "formula", formula: "=2"}},
  }})).status).toBe("committed");
  expect((await runtime.execute({kind: "dataValidation.update", sheetId: "sheet-1", ruleId: dv.id, definition: {
    ranges: dv.ranges, allowBlank: false, invalidBehavior: "reject", condition: {kind: "number", mode: "decimal", operator: "between",
      formulaAnchor: {row: 0, col: 0}, operand: {kind: "formula", formula: "=B7>3"}, operand2: {kind: "formula", formula: "=2"}},
  }})).status).toBe("committed");
  const after = runtime.snapshot();
  for (const [rule, original] of [[after.document().sheets["sheet-1"].conditionalFormats![0], cf],
    [after.document().sheets["sheet-1"].dataValidationRules![0], dv]]) {
    expect(rule.formulaBindings).toHaveLength(2);
    expect(rule.formulaBindings![0]).toEqual(original.formulaBindings![0]);
    expect(rule.formulaBindings![1].bindings).toHaveLength(1);
    expect(rule.formulaBindings![1].bindings.every(binding => binding.transforms.length === 0)).toBe(true);
  }
  expect(after.format("sheet-1", point)).toMatchObject({format: {bold: true}});
  const replay = loadWorkbookRuntime(after.document(), {}, () => {});
  if (replay.status !== "loaded") throw new Error(JSON.stringify(replay));
  expect((await replay.runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{...point, input: "2"}]})).status).toBe("committed");
});

it("preserves surviving rule instances and authors only new coverage when ranges change", async () => {
  const loaded = loadWorkbookRuntime(await saved(), {}, () => {});
  if (loaded.status !== "loaded") throw new Error(JSON.stringify(loaded));
  const runtime = loaded.runtime, before = runtime.snapshot().document();
  const cf = before.sheets["sheet-1"].conditionalFormats![0], dv = before.sheets["sheet-1"].dataValidationRules![0];
  // Trim early rows and extend past the original coverage without rebasing.
  const ranges = [{start: {row: 10, col: 0}, end: {row: 18, col: 0}}];
  const formatEdit = await runtime.execute({kind: "conditionalFormat.update", sheetId: "sheet-1", ruleId: cf.id,
    definition: {ranges, formulaAnchor: cf.formulaAnchor, condition: cf.condition, format: cf.format}});
  expect(formatEdit.status).toBe("committed");
  const validationEdit = await runtime.execute({kind: "dataValidation.update", sheetId: "sheet-1", ruleId: dv.id,
    definition: {ranges, condition: dv.condition, invalidBehavior: dv.invalidBehavior, allowBlank: dv.allowBlank}});
  expect(validationEdit.status).toBe("committed");
  const after = runtime.snapshot();
  for (const rule of [after.document().sheets["sheet-1"].conditionalFormats![0], after.document().sheets["sheet-1"].dataValidationRules![0]]) {
    const bindings = rule.formulaBindings![0].bindings;
    const at = (row: number) => readStructuralFormulaBinding(bindings.find(item => item.range.start.row <= row && item.range.end.row >= row)!, {row, col: 0}, budget());
    expect(at(11)).toBe("=B17>3");
    // New coverage uses the current displayed B7 template for both families.
    expect(at(18)).toBe("=B25>3");
    expect(bindings).toHaveLength(2);
    expect(bindings.every(item => item.range.start.row >= 10 && item.range.end.row <= 18)).toBe(true);
  }
  expect(after.format("sheet-1", {row: 11, col: 0})).toMatchObject({format: {bold: true}});
  const replay = loadWorkbookRuntime(after.document(), {}, () => {});
  if (replay.status !== "loaded") throw new Error(JSON.stringify(replay));
  expect((await replay.runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 11, col: 0, input: "1"}]})).status).toBe("committed");
  if (validationEdit.status !== "committed" || formatEdit.status !== "committed") throw new Error("Missing history");
  expect((await runtime.restore(validationEdit.commit.history, "undo")).status).toBe("committed");
  expect((await runtime.restore(formatEdit.commit.history, "undo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(before);
});
