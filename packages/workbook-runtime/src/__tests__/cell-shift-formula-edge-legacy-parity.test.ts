import {expect, it, vi} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime, type WorkbookCommand} from "../index";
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
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after.document())), {}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
  try {expect(loaded.runtime.snapshot().document()).toEqual(after.document());} finally {loaded.runtime.dispose();}
}
// The replacement has no separate canInsertCells API. Validate the same semantic
// command against a detached reconstructed runtime to prove the dry-run outcome.
async function canApply(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(runtime.snapshot().document())), {}, () => {});
  if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
  try {return (await loaded.runtime.execute(command)).status === "committed";} finally {loaded.runtime.dispose();}
}
it.each(([
  "cell", "conditional-format", "data-validation-custom", "data-validation-numeric", "named-formula", "table-calculated", "table-custom-total",
] as const).flatMap(owner => [
  {owner, shift: "down", axis: "row" as const, reference: "B5"},
  {owner, shift: "right", axis: "column" as const, reference: "E2"},
]))("uses the $owner reference-space policy for $shift insertion overflow", async ({owner, axis, reference}) => {
  const seed = createWorkbookRuntime({rows: 5, cols: 5}, () => {});
  let runtime = seed;
  try {
    const ownerId = "sheet-2";
    await commit(seed, {kind: "sheet.create", name: "Sheet2"});
    const formula = `=Sheet1!${reference}`, safeOwnerRange = {start: {row: 0, col: 0}, end: {row: 0, col: 0}};
    if (owner === "cell") await commit(seed, {kind: "cells.edit", sheetId: ownerId, row: 0, col: 0, input: formula});
    else if (owner === "conditional-format") await commit(seed, {kind: "conditionalFormat.create", sheetId: ownerId,
      definition: {ranges: [safeOwnerRange], condition: {type: "formula", formula: `${formula}>0`}, format: {bold: true}}});
    else if (owner === "data-validation-custom") await commit(seed, {kind: "dataValidation.create", sheetId: ownerId,
      definition: {ranges: [safeOwnerRange], condition: {kind: "customFormula", formula: `${formula}>0`, formulaAnchor: {row: 0, col: 0}}, allowBlank: true, invalidBehavior: "reject"}});
    else if (owner === "data-validation-numeric") await commit(seed, {kind: "dataValidation.create", sheetId: ownerId,
      definition: {ranges: [safeOwnerRange], condition: {kind: "number", mode: "wholeNumber", operator: "greaterThan", operand: {kind: "formula", formula}},
        allowBlank: true, invalidBehavior: "reject"}});
    else if (owner === "named-formula") await commit(seed, {kind: "name.setFormula", name: "OverflowFormula", sheetId: ownerId, baseCell: {row: 0, col: 0}, refersTo: formula});
    else {
      await commit(seed, {kind: "cells.edit", sheetId: ownerId, row: 0, col: 0, input: "Header"});
      await commit(seed, {kind: "table.create", sheetId: ownerId, start: {row: 0, col: 0}, end: {row: 1, col: 0}, hasHeaders: true});
      if (owner === "table-calculated") await commit(seed, {kind: "table.setColumnFormula", tableId: "table-1",
        columnId: seed.snapshot().document().tables["table-1"].columns[0].id, formula, overridePolicy: "replace"});
      const document = JSON.parse(JSON.stringify(seed.snapshot().document()));
      const column = document.tables["table-1"].columns[0];
      if (owner === "table-calculated") column.calculatedFormula = formula;
      else column.total = {function: "sum", customFormula: formula};
      const loaded = loadWorkbookRuntime(document, {}, () => {});
      expect(loaded.status, JSON.stringify(loaded)).toBe("loaded");
      if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
      runtime = loaded.runtime;
      expect(runtime.snapshot().document()).toEqual(document);
    }
    const before = runtime.snapshot(), listener = vi.fn();
    runtime.subscribe(listener);
    const command: WorkbookCommand = {kind: "range.shiftCells", sheetId, axis, operation: "insert",
      range: {start: {row: 1, col: 1}, end: {row: 1, col: 1}}};
    if (owner === "conditional-format" || owner === "data-validation-custom" || owner === "data-validation-numeric") {
      expect(await canApply(runtime, command)).toBe(true);
      expect(runtime.snapshot()).toBe(before);
      await commit(runtime, command);
      const sheet = runtime.snapshot().document().sheets[ownerId];
      const rules = owner === "conditional-format" ? sheet.conditionalFormats! : sheet.dataValidationRules!;
      expect(rules).toHaveLength(1); expect(rules[0].formulaBindings).toBeUndefined();
      const shifted = axis === "row" ? "=Sheet1!B6" : "=Sheet1!F2";
      expect(rules[0].condition).toMatchObject(owner === "data-validation-numeric"
        ? {operand: {kind: "formula", formula: shifted}} : {formula: `${shifted}>0`});
      return;
    }
    expect(await canApply(runtime, command)).toBe(false);
    expect(runtime.snapshot()).toBe(before);
    expect((await runtime.execute(command)).status).toBe("rejected");
    expect(runtime.snapshot()).toBe(before);
    expect(runtime.snapshot().document()).toEqual(before.document());
    expect(runtime.snapshot().revision).toBe(before.revision);
    expect(listener).not.toHaveBeenCalled();
  } finally {runtime.dispose(); if (seed !== runtime) seed.dispose();}
});

it.each(["down", "right"] as const)("does not reject %s for an unrelated pre-existing #REF! formula", async shift => {
  const runtime = createWorkbookRuntime({rows: 5, cols: 5}, () => {});
  try {
    await commit(runtime, {kind: "sheet.create", name: "Sheet2"});
    await commit(runtime, {kind: "cells.edit", sheetId: "sheet-2", row: 0, col: 0, input: "=#REF!+Sheet1!A1"});
    const command: WorkbookCommand = {kind: "range.shiftCells", sheetId, axis: shift === "down" ? "row" : "column", operation: "insert",
      range: {start: {row: 1, col: 1}, end: {row: 1, col: 1}}};
    const before = runtime.snapshot();
    expect(await canApply(runtime, command)).toBe(true);
    expect(runtime.snapshot()).toBe(before);
    await commit(runtime, command);
    expect(runtime.snapshot().cell("sheet-2", {row: 0, col: 0})?.input).toBe("=#REF!+Sheet1!A1");
  } finally {runtime.dispose();}
});
