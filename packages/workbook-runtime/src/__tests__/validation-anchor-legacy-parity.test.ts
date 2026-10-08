import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type WorkbookRuntime} from "../index";
const sheetId = "sheet-1";
const create = () => createWorkbookRuntime({rows: 20, cols: 8}, () => {});
async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const before = runtime.snapshot().document(), result = await runtime.execute(command);
  expect(result.status).toBe("committed");
  if (result.status !== "committed") throw new Error(JSON.stringify(result));
  const after = runtime.snapshot().document();
  expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(before);
  expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(after);
}
const write = (row: number, input: string): WorkbookCommand => ({kind: "cells.write", sheetId, writes: [{row, col: 0, input}]});
const condition = (runtime: WorkbookRuntime) => runtime.snapshot().sheet(sheetId).dataValidationRules![0].condition;

it("preserves the original formula anchor after partially clearing numeric validation", async () => {
  const runtime = create();
  try {
    await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input: "2"}, {row: 1, col: 1, input: "7"}]});
    await commit(runtime, {kind: "dataValidation.create", sheetId, definition: {
      ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 0}}], allowBlank: true, invalidBehavior: "reject",
      condition: {kind: "number", mode: "decimal", operator: "equal", operand: {kind: "formula", formula: "=B1"}, formulaAnchor: {row: 0, col: 0}},
    }});
    await commit(runtime, {kind: "dataValidation.clearRanges", sheetId, ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}]});
    expect(condition(runtime)).toMatchObject({operand: {kind: "formula", formula: "=B1"}, formulaAnchor: {row: 0, col: 0}});
    await commit(runtime, write(1, "7"));
    expect(await runtime.execute(write(1, "2"))).toMatchObject({status: "rejected", code: "dataValidation"});
  } finally {runtime.dispose();}
});

it("rewrites numeric validation operands and anchors through row insertion and name and sheet renames", async () => {
  const runtime = create();
  try {
    await commit(runtime, {kind: "sheet.create", name: "Sheet2"});
    await commit(runtime, {kind: "cells.write", sheetId: "sheet-2", writes: [{row: 0, col: 0, input: "6"}]});
    await commit(runtime, {kind: "name.setRange", name: "Limit", sheetId: "sheet-2", start: {row: 0, col: 0}});
    await commit(runtime, {kind: "dataValidation.create", sheetId, definition: {
      ranges: [{start: {row: 1, col: 0}, end: {row: 2, col: 0}}], allowBlank: true, invalidBehavior: "reject",
      condition: {kind: "number", mode: "decimal", operator: "between", operand: {kind: "formula", formula: "=B2"},
        operand2: {kind: "formula", formula: "=Limit+Sheet2!A1"}, formulaAnchor: {row: 1, col: 0}},
    }});
    await commit(runtime, {kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "insert", index: 0, count: 1});
    await commit(runtime, {kind: "name.rename", name: "Limit", newName: "RenamedLimit"});
    await commit(runtime, {kind: "sheet.rename", sheetId: "sheet-2", name: "Inputs"});
    const expected = {operand: {kind: "formula", formula: "=B3"}, operand2: {kind: "formula", formula: "=RenamedLimit+Inputs!A1"}, formulaAnchor: {row: 2, col: 0}};
    expect(condition(runtime)).toMatchObject(expected);
    await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 2, col: 1, input: "2"}]});
    await commit(runtime, write(2, "6"));
    expect(await runtime.execute(write(2, "13"))).toMatchObject({status: "rejected", code: "dataValidation"});
    const document = JSON.parse(JSON.stringify(runtime.snapshot().document()));
    expect(document.sheets[sheetId].dataValidationRules[0].condition).toMatchObject(expected);
    const loaded = loadWorkbookRuntime(document, {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw new Error("Expected reload");
    expect(condition(loaded.runtime)).toMatchObject(expected);
    loaded.runtime.dispose();
  } finally {runtime.dispose();}
});

it("resolves formula-defined names in numeric validation operands", async () => {
  const runtime = create();
  try {
    await commit(runtime, {kind: "name.setFormula", name: "Limit", sheetId, baseCell: {row: 0, col: 0}, refersTo: "=10"});
    await commit(runtime, {kind: "dataValidation.create", sheetId, definition: {
      ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}], allowBlank: false, invalidBehavior: "reject",
      condition: {kind: "number", mode: "decimal", operator: "greaterThan", operand: {kind: "formula", formula: "=Limit"}, formulaAnchor: {row: 0, col: 0}},
    }});
    await commit(runtime, write(0, "11"));
    expect(await runtime.execute(write(0, "9"))).toMatchObject({status: "rejected", code: "dataValidation"});
  } finally {runtime.dispose();}
});

it("rebases both numeric validation operands before deleting their anchor row", async () => {
  const runtime = create();
  try {
    await commit(runtime, {kind: "cells.write", sheetId, writes: [1, 2, 3].map((value, row) => ({row, col: 1, input: String(value)}))});
    await commit(runtime, {kind: "dataValidation.create", sheetId, definition: {
      ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 0}}], allowBlank: false, invalidBehavior: "reject",
      condition: {kind: "number", mode: "decimal", operator: "between", operand: {kind: "formula", formula: "=B1"},
        operand2: {kind: "formula", formula: "=B1+10"}, formulaAnchor: {row: 0, col: 0}},
    }});
    await commit(runtime, {kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "delete", index: 0, count: 1});
    expect(condition(runtime)).toMatchObject({operand: {kind: "formula", formula: "=B1"}, operand2: {kind: "formula", formula: "=B1+10"}, formulaAnchor: {row: 0, col: 0}});
    await commit(runtime, write(0, "2"));
    await commit(runtime, write(1, "3"));
  } finally {runtime.dispose();}
});
