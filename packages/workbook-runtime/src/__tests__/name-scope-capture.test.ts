import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {getNamedRangeStorageKey} from "@msheet/core/named-ranges";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";
const cell = {row: 0, col: 0}, sheetId = "sheet-1", key = getNamedRangeStorageKey;
const number = (value: number) => ({kind: "number", value});

it.each([
  ["conditionalFormat", null], ["definedName", null], ["conditionalFormat", "Book"], ["definedName", "Book"],
] as const)("preflights retained %s programs with workbook qualifier %s", async (owner, workbookName) => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10, settings: {workbookName}}, () => {});
  for (const command of [
    {kind: "sheet.create", name: "Local"},
    {kind: "name.setFormula", name: "Rate", sheetId, baseCell: cell, refersTo: "=2"},
    {kind: "name.setFormula", name: "Tax", sheetId: "sheet-2", baseCell: cell, refersTo: "=7", scope: {kind: "worksheet", sheetId: "sheet-2"}},
    ...(owner === "conditionalFormat" ? [{kind: "conditionalFormat.create" as const, sheetId: "sheet-2", definition: {
      ranges: [{start: cell, end: {row: 2, col: 0}}], condition: {type: "formula" as const, formula: "=Rate=2"}, format: {bold: true}}}]
      : [{kind: "name.setFormula" as const, name: "Derived", sheetId, baseCell: cell, refersTo: "=Rate*2"}]),
    {kind: "sheet.spliceAxis", sheetId: "sheet-2", axis: "row", operation: "insert", index: 0, count: 1},
  ] satisfies WorkbookCommand[]) expect((await runtime.execute(command)).status).toBe("committed");
  const renamed = await runtime.execute({kind: "name.rename", name: "Rate", newName: "Tax"});
  expect(renamed.status, JSON.stringify(renamed)).toBe("committed");
  const loaded = loadWorkbookRuntime(runtime.snapshot().document(), {}, () => {});
  expect(loaded.status, JSON.stringify(loaded)).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(loaded.status);
  if (owner === "conditionalFormat") {
    const range = {start: {row: 1, col: 0}, end: {row: 3, col: 0}};
    expect(loaded.runtime.snapshot().formats("sheet-2", range).map(entry => entry.format?.bold)).toEqual([true, true, true]);
  } else expect(loaded.runtime.snapshot().definedNameValue(key("Derived"), "sheet-2", cell)).toEqual({kind: "scalar", value: number(4)});
});

it.each([["global", null], ["local", null], ["global", "Book"], ["local", "Book"]] as const)("preserves an unbound validation list through a %s name capture (workbook: %s) and later structural edits", async (direction, workbookName) => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10, settings: {workbookName}}, () => {});
  const scope = {kind: "worksheet" as const, sheetId};
  const sourceName = direction === "global" ? "Rate" : "Tax";
  for (const command of [
    {kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input: "2"}, {row: 0, col: 2, input: "7"}]},
    {kind: "name.setRange", name: sourceName, sheetId, start: {row: 0, col: 1}},
    {kind: "name.setRange", name: direction === "global" ? "Tax" : "Rate", sheetId, start: {row: 0, col: 2}, scope},
    {kind: "dataValidation.create", sheetId, definition: {ranges: [{start: cell, end: {row: 2, col: 0}}], allowBlank: false,
      invalidBehavior: "reject", condition: {kind: "list", source: {kind: "namedRange", name: sourceName}}}},
  ] satisfies WorkbookCommand[]) expect((await runtime.execute(command)).status).toBe("committed");
  const before = runtime.snapshot().document();
  const renamed = await runtime.execute({kind: "name.rename", name: "Rate", newName: "Tax", ...(direction === "local" ? {scope} : {})});
  expect(renamed.status, JSON.stringify(renamed)).toBe("committed");
  if (renamed.status !== "committed") throw Error(renamed.status);
  const after = runtime.snapshot().document();
  await runtime.restore(renamed.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
  await runtime.restore(renamed.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
  const loaded = loadWorkbookRuntime(after, {}, () => {});
  expect(loaded.status, JSON.stringify(loaded)).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(loaded.status);
  for (const command of [
    {kind: "sheet.rename", sheetId, name: "Renamed Sheet"},
    {kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "insert", index: 0, count: 1},
    {kind: "name.rename", name: "Tax", newName: "Choices"},
  ] satisfies WorkbookCommand[]) expect((await loaded.runtime.execute(command)).status).toBe("committed");
  const reloaded = loadWorkbookRuntime(loaded.runtime.snapshot().document(), {}, () => {});
  expect(reloaded.status, JSON.stringify(reloaded)).toBe("loaded");
  if (reloaded.status !== "loaded") throw Error(reloaded.status);
  expect((await reloaded.runtime.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 0, input: "2"}]})).status).toBe("committed");
  expect((await reloaded.runtime.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 0, input: "7"}]})).status).toBe("rejected");
});

it.each([false, true])("preserves validation list captures without a workbook label (existing bindings: %s)", async bound => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  for (const command of [
    {kind: "name.setRange", name: "Rate", sheetId, start: {row: 0, col: 1}},
    {kind: "name.setRange", name: "Tax", sheetId, start: {row: 0, col: 2}, scope: {kind: "worksheet", sheetId}},
    {kind: "dataValidation.create", sheetId, definition: {ranges: [{start: cell, end: {row: 2, col: 0}}], allowBlank: true,
      invalidBehavior: "reject", condition: {kind: "list", source: {kind: "namedRange", name: "Rate"}}}},
  ] satisfies WorkbookCommand[]) expect((await runtime.execute(command)).status).toBe("committed");
  if (bound) expect((await runtime.execute({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "insert", index: 0, count: 1})).status).toBe("committed");
  const before = runtime.snapshot().document();
  const renamed = await runtime.execute({kind: "name.rename", name: "Rate", newName: "Tax"});
  expect(renamed.status).toBe("committed");
  if (renamed.status !== "committed") throw Error(renamed.status);
  const after = runtime.snapshot().document();
  expect(loadWorkbookRuntime(after, {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {}).status).toBe("loaded");
  await runtime.restore(renamed.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
  await runtime.restore(renamed.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
});

it.each([null, "My Book"])("qualifies renamed global references captured by worksheet names or lambda parameters (workbook: %s)", async workbookName => {
  const qualifier = workbookName ? "'My Book'" : "[0]";
  const runtime = createWorkbookRuntime({rows: 10, cols: 10, settings: {workbookName}, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  for (const command of [
    {kind: "sheet.create", name: "Local"},
    {kind: "name.setFormula", name: "Rate", sheetId, baseCell: cell, refersTo: "=2"},
    {kind: "name.setFormula", name: "Tax", sheetId: "sheet-2", baseCell: cell, refersTo: "=7", scope: {kind: "worksheet", sheetId: "sheet-2"}},
    {kind: "name.setFormula", name: "Twice", sheetId, baseCell: cell, refersTo: "=Rate*2"},
    {kind: "cells.write", sheetId: "sheet-2", writes: [{...cell, input: "=Rate+Tax"}, {row: 1, col: 0, input: "=LAMBDA(Tax,Rate+Tax)(3)"}]},
  ] satisfies WorkbookCommand[]) expect((await runtime.execute(command)).status).toBe("committed");
  const before = runtime.snapshot().document();
  const result = await runtime.execute({kind: "name.rename", name: "Rate", newName: "Tax"});
  expect(result.status, JSON.stringify(result)).toBe("committed");
  if (result.status !== "committed") throw Error(result.status);
  const snapshot = runtime.snapshot(), after = snapshot.document();
  expect(snapshot.cell("sheet-2", cell)).toMatchObject({input: `=${qualifier}!Tax+Tax`, value: number(9)});
  expect(snapshot.cell("sheet-2", {row: 1, col: 0})).toMatchObject({input: `=LAMBDA(Tax,${qualifier}!Tax+Tax)(3)`, value: number(5)});
  expect(snapshot.definedNameValue(key("Twice"), "sheet-2", cell)).toEqual({kind: "scalar", value: number(4)});
  const loaded = loadWorkbookRuntime(after, {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  expect(loaded.status, JSON.stringify(loaded)).toBe("loaded");
  if (loaded.status === "loaded") expect(loaded.runtime.snapshot().definedNameValue(key("Twice"), "sheet-2", cell)).toEqual({kind: "scalar", value: number(4)});
  await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
  await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
});

it.each([null, "Book"])("preserves existing global uses when a local rename introduces the same spelling (workbook: %s)", async workbookName => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10, settings: {workbookName}, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  const scope = {kind: "worksheet" as const, sheetId};
  for (const command of [
    {kind: "sheet.create", name: "Other"},
    {kind: "name.setFormula", name: "Rate", sheetId, baseCell: cell, refersTo: "=2"},
    {kind: "name.setFormula", name: "Tax", sheetId, baseCell: cell, refersTo: "=11"},
    {kind: "name.setFormula", name: "Rate", sheetId, baseCell: cell, refersTo: "=7", scope},
    {kind: "name.setFormula", name: "Combined", sheetId, baseCell: cell, refersTo: "=Rate+Tax"},
    {kind: "cells.write", sheetId, writes: [{...cell, input: "=Rate+Tax"}, {row: 1, col: 0, input: "=LAMBDA(Tax,Rate+Tax)(3)"}]},
  ] satisfies WorkbookCommand[]) expect((await runtime.execute(command)).status).toBe("committed");
  expect((await runtime.execute({kind: "name.rename", name: "Rate", newName: "Tax", scope})).status).toBe("committed");
  const snapshot = runtime.snapshot();
  expect(snapshot.cell(sheetId, cell)).toMatchObject({input: `=Tax+${workbookName ?? "[0]"}!Tax`, value: number(18)});
  expect(snapshot.cell(sheetId, {row: 1, col: 0})).toMatchObject({input: "=LAMBDA(Tax,Sheet1!Tax+Tax)(3)", value: number(10)});
  expect(snapshot.definedNameValue(key("Combined"), sheetId, cell)).toEqual({kind: "scalar", value: number(18)});
  expect(snapshot.definedNameValue(key("Combined"), "sheet-2", cell)).toEqual({kind: "scalar", value: number(13)});
  expect(loadWorkbookRuntime(snapshot.document(), {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {}).status).toBe("loaded");
});

it("preserves namespace overlap and lexical captures without a workbook label", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  for (const command of [
    {kind: "name.setFormula", name: "Rate", sheetId, baseCell: cell, refersTo: "=2"},
    {kind: "name.setFormula", name: "Tax", sheetId, baseCell: cell, refersTo: "=7", scope: {kind: "worksheet", sheetId}},
  ] satisfies WorkbookCommand[]) expect((await runtime.execute(command)).status).toBe("committed");
  const result = await runtime.execute({kind: "name.rename", name: "Rate", newName: "Tax"});
  expect(result.status).toBe("committed");
  if (result.status !== "committed") throw Error(result.status);
  await runtime.restore(result.commit.history, "undo");
  await runtime.execute({kind: "cells.write", sheetId, writes: [{...cell, input: "=LAMBDA(Tax,Rate+Tax)(1)"}]});
  const before = runtime.snapshot().document();
  const renamed = await runtime.execute({kind: "name.rename", name: "Rate", newName: "Tax"});
  expect(renamed.status).toBe("committed");
  if (renamed.status !== "committed") throw Error(renamed.status);
  const after = runtime.snapshot().document();
  expect(loadWorkbookRuntime(after, {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {}).status).toBe("loaded");
  await runtime.restore(renamed.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
  await runtime.restore(renamed.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
});

it("publishes formula and hyperlink scope rewrites together", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10, settings: {workbookName: "Book"}}, () => {});
  for (const command of [
    {kind: "name.setRange", name: "Rate", sheetId, start: {row: 1, col: 0}},
    {kind: "name.setRange", name: "Tax", sheetId, start: {row: 2, col: 0}, scope: {kind: "worksheet", sheetId}},
    {kind: "cells.write", sheetId, writes: [{...cell, input: "=Rate"}]},
    {kind: "cells.annotate", sheetId, writes: [{...cell, hyperlink: {kind: "namedRange", name: "Rate"}}]},
  ] satisfies WorkbookCommand[]) expect((await runtime.execute(command)).status).toBe("committed");
  const before = runtime.snapshot();
  let publications = 0; runtime.subscribe(() => publications++);
  expect(await runtime.execute({kind: "name.rename", name: "Rate", newName: "Tax"})).toMatchObject({status: "committed"});
  expect(runtime.snapshot().cell(sheetId, cell)).toMatchObject({input: "=Book!Tax", hyperlink: {kind: "namedRange", name: "Tax", scope: {kind: "workbook"}}});
  expect(runtime.snapshot()).not.toBe(before); expect(publications).toBe(1);
});
