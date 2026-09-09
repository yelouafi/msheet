import {expect, it} from "vitest";
import {createFormulaFunctionRegistry} from "@msheet/formula-language";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type SingleWorkbookCommand, type WorkbookDocument} from "../index";
import {moveValidationRules} from "../features/move-validation-rules";
import {moveRangeRulePlacements} from "../features/move-range-rule-placements";
import {createMoveFormulaNameScope} from "../features/move-formula-name-scope";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
import {validationListFormula} from "../features/validation-list-formula";
import {isValidNamedRangeName} from "@msheet/core/named-ranges";

const budget = () => createCalculationBudget(resolveCalculationLimits());
const registry = createFormulaFunctionRegistry([], {includeDefaultPacks: false});
const source = {id: "sheet-1", name: "Source", rows: 10, cols: 10}, target = {...source, id: "sheet-2", name: "Target"};
const point = {row: 0, col: 0}, end = {row: 1, col: 0}, start = {row: 5, col: 2};
const bounds = {topLeft: point, bottomRight: end};
const write = (input: string, row = 5): SingleWorkbookCommand => ({kind: "cells.write", sheetId: target.id, writes: [{row, col: 2, input}]});

async function fixture(kind: "local" | "globalFormula" | "unresolved", name = "Choices") {
  const declaredName = isValidNamedRangeName(name) ? name : "Choices";
  const original = createWorkbookRuntime({rows: 10, cols: 10, formulaFunctionPacks: []}, () => {});
  const commands: WorkbookCommand[] = [
    {kind: "sheet.rename", sheetId: source.id, name: source.name}, {kind: "sheet.create", name: target.name},
    {kind: "cells.write", sheetId: source.id, writes: [{row: 0, col: 1, input: "Original"}]},
    {kind: "cells.write", sheetId: target.id, writes: [{row: 0, col: 1, input: "Wrong"}]},
    {kind: "name.setRange", name: declaredName, scope: {kind: "worksheet", sheetId: target.id}, sheetId: target.id, start: {row: 0, col: 1}},
  ];
  if (kind === "local") commands.push({kind: "name.setRange", name: declaredName, scope: {kind: "worksheet", sheetId: source.id},
    sheetId: source.id, start: {row: 0, col: 1}});
  if (kind === "globalFormula") commands.push({kind: "name.setFormula", name: declaredName, sheetId: source.id,
    baseCell: point, refersTo: "=Source!$B$1"});
  commands.push({kind: "dataValidation.create", sheetId: source.id, definition: {ranges: [{start: point, end}], allowBlank: false,
    invalidBehavior: "reject", condition: {kind: "list", source: {kind: "namedRange", name}}}});
  for (const command of commands) expect((await original.execute(command)).status).toBe("committed");
  const captured = original.snapshot().document(), rules = captured.sheets[source.id].dataValidationRules!;
  const nameScope = createMoveFormulaNameScope(Object.values(captured.namedRanges), [source, target], source.id, target.id, "Budget", budget());
  const placements = moveRangeRulePlacements(rules, [], source, target, bounds, start, 1, rules.map(rule => rule.id), budget());
  const moved = moveValidationRules(placements.placements, [source, target], {bounds, start, nameScope}, budget(), registry);
  // Public move composition is still under construction. Load the participant's
  // actual durable output to exercise real command validation and lifecycle code.
  const document: WorkbookDocument = JSON.parse(JSON.stringify(captured));
  document.settings.workbookName = "Budget";
  for (const sheet of moved) document.sheets[sheet.sheetId].dataValidationRules = JSON.parse(JSON.stringify(sheet.rules));
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(document)), {formulaFunctionPacks: []}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw new Error(loaded.message);
  return {runtime: loaded.runtime, original, moved};
}

it("preserves a moved local list through serialization, source rename and source value edits", async () => {
  const {runtime, original} = await fixture("local");
  expect((await runtime.execute(write("Original"))).status).toBe("committed");
  const before = runtime.snapshot();
  expect(await runtime.execute(write("Wrong"))).toMatchObject({status: "rejected", code: "dataValidation"});
  expect(runtime.snapshot()).toBe(before);
  expect((await runtime.execute({kind: "sheet.rename", sheetId: source.id, name: "Input Data"})).status).toBe("committed");
  expect((await runtime.execute({kind: "cells.write", sheetId: source.id, writes: [{row: 0, col: 1, input: "Updated"}]})).status).toBe("committed");
  const restored = loadWorkbookRuntime(JSON.parse(JSON.stringify(runtime.snapshot().document())), {formulaFunctionPacks: []}, () => {});
  expect(restored.status).toBe("loaded");
  if (restored.status !== "loaded") throw new Error(restored.message);
  expect((await restored.runtime.execute(write("Updated", 6))).status).toBe("committed");
  expect((await restored.runtime.execute(write("Wrong", 6))).status).toBe("rejected");
  expect(original.snapshot().document().sheets[source.id].dataValidationRules![0].formulaBindings).toBeUndefined();
});

it("resolves a shadowed workbook formula name and follows prospective edits", async () => {
  const {runtime} = await fixture("globalFormula");
  expect((await runtime.execute(write("Original"))).status).toBe("committed");
  expect((await runtime.execute(write("Wrong"))).status).toBe("rejected");
  expect((await runtime.execute({kind: "workbook.batch", commands: [write("Changed", 6),
    {kind: "cells.write", sheetId: source.id, writes: [{row: 0, col: 1, input: "Changed"}]}]})).status).toBe("committed");
});

it("keeps an unresolved source name from selecting a target-local name", async () => {
  const {runtime} = await fixture("unresolved");
  expect((await runtime.execute(write("Wrong"))).status).toBe("rejected");
  expect((await runtime.execute({kind: "name.setRange", name: "Choices", scope: {kind: "worksheet", sheetId: source.id},
    sheetId: source.id, start: {row: 0, col: 1}})).status).toBe("committed");
  expect((await runtime.execute(write("Original"))).status).toBe("committed");
});

it("does not resurrect a deleted source when a new sheet reuses its name", async () => {
  const {runtime} = await fixture("local");
  expect((await runtime.execute({kind: "sheet.delete", sheetId: source.id})).status).toBe("committed");
  expect((await runtime.execute({kind: "sheet.create", name: source.name})).status).toBe("committed");
  expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-3", writes: [{row: 0, col: 1, input: "Replacement"}]})).status).toBe("committed");
  expect((await runtime.execute({kind: "name.setRange", name: "Choices", scope: {kind: "worksheet", sheetId: "sheet-3"},
    sheetId: "sheet-3", start: {row: 0, col: 1}})).status).toBe("committed");
  const before = runtime.snapshot();
  expect((await runtime.execute(write("Replacement"))).status).toBe("rejected");
  expect((await runtime.execute(write("Wrong"))).status).toBe("rejected");
  expect(runtime.snapshot()).toBe(before);
});

it("does not interpret invalid name text as a formula expression", async () => {
  for (const name of ["B1", "Choices+1", 'IF(TRUE,"Wrong","Original")']) {
    expect(validationListFormula({kind: "list", source: {kind: "namedRange", name}})).toBeUndefined();
    const {runtime} = await fixture("unresolved", name);
    expect((await runtime.execute(write("Wrong"))).status).toBe("rejected");
  }
});

it("preserves scope for names that otherwise tokenize as cells or localized booleans", async () => {
  for (const name of ["A1048577", "ABCD1", "VRAI"]) for (const kind of ["local", "globalFormula"] as const) {
    expect(validationListFormula({kind: "list", source: {kind: "namedRange", name}})).toBe(`='${name}'`);
    const {runtime} = await fixture(kind, name);
    expect((await runtime.execute(write("Original"))).status).toBe("committed");
    expect((await runtime.execute(write("Wrong"))).status).toBe("rejected");
    expect((await runtime.execute({kind: "sheet.rename", sheetId: source.id, name: "Input Data"})).status).toBe("committed");
    expect((await runtime.execute(write("Original", 6))).status).toBe("committed");
  }
});

it("retains explicit moved scope through a later copy and structural source edit", async () => {
  const {runtime} = await fixture("local");
  expect((await runtime.execute(write("Original"))).status).toBe("committed");
  expect((await runtime.execute({kind: "range.copy", sourceSheetId: target.id, targetSheetId: target.id,
    sourceRange: {start, end: start}, targetStart: {row: 5, col: 5}})).status).toBe("committed");
  expect((await runtime.execute({kind: "sheet.spliceAxis", sheetId: source.id, axis: "row", operation: "insert", index: 0, count: 1})).status).toBe("committed");
  expect((await runtime.execute({kind: "cells.write", sheetId: source.id, writes: [{row: 1, col: 1, input: "Updated"}]})).status).toBe("committed");
  expect((await runtime.execute({kind: "cells.write", sheetId: target.id, writes: [{row: 5, col: 5, input: "Updated"}]})).status).toBe("committed");
  expect((await runtime.execute({kind: "cells.write", sheetId: target.id, writes: [{row: 5, col: 5, input: "Wrong"}]})).status).toBe("rejected");
});

it("allows ordinary copied named lists to use the destination's local name", async () => {
  const {original} = await fixture("local");
  expect((await original.execute({kind: "cells.write", sheetId: source.id, writes: [{...point, input: "Original"}]})).status).toBe("committed");
  const copy = {kind: "range.copy" as const, sourceSheetId: source.id, targetSheetId: target.id,
    sourceRange: {start: point, end: point}, targetStart: start};
  const before = original.snapshot();
  expect(await original.execute(copy)).toMatchObject({status: "rejected", code: "dataValidation"});
  expect(original.snapshot()).toBe(before);
  expect((await original.execute({kind: "workbook.batch", commands: [copy,
    {kind: "cells.write", sheetId: target.id, writes: [{row: 0, col: 1, input: "Original"}]}]})).status).toBe("committed");
  expect((await original.execute({kind: "cells.write", sheetId: target.id, writes: [{row: 0, col: 1, input: "Wrong"}]})).status).toBe("committed");
  expect((await original.execute(write("Wrong"))).status).toBe("committed");
  expect((await original.execute(write("Original"))).status).toBe("rejected");
});
