import {expect, it} from "vitest";
import {FULL_PRESET_FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type WorkbookRuntime} from "../index";

const sheetId = "sheet-1";
const create = () => createWorkbookRuntime({rows: 20, cols: 8, formulaFunctionPacks: FULL_PRESET_FORMULA_FUNCTION_PACKS}, () => {});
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
const condition = (runtime: WorkbookRuntime) => runtime.snapshot().sheet(sheetId).dataValidationRules?.[0]?.condition;
const write = (col: number, input: string): WorkbookCommand => ({kind: "cells.write", sheetId, writes: [{row: 0, col, input}]});
const custom = (row: number, col: number, endRow: number, formula: string): WorkbookCommand => ({kind: "dataValidation.create", sheetId, definition: {
  ranges: [{start: {row, col}, end: {row: endRow, col}}], allowBlank: false, invalidBehavior: "reject",
  condition: {kind: "customFormula", formula, formulaAnchor: {row, col}},
}});

it("rewrites original validation table and column names and breaks a deleted structured target", async () => {
  const runtime = create();
  try {
    await commit(runtime, {kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "Item"}, {row: 0, col: 1, input: "Qty"},
      {row: 1, col: 0, input: "1"}, {row: 1, col: 1, input: "2"},
    ]});
    await commit(runtime, {kind: "table.create", sheetId, name: "Orders", start: {row: 0, col: 0}, end: {row: 1, col: 1}});
    await commit(runtime, custom(0, 4, 0, "=SUM(Orders[Item])<0"));
    expect(runtime.snapshot().sheet(sheetId).dataValidationRules?.[0]?.id).toBe("rule-1");
    const reject = async () => {
      const before = runtime.snapshot();
      expect(await runtime.execute(write(4, "x"))).toMatchObject({status: "rejected", code: "dataValidation"});
      expect(runtime.snapshot()).toBe(before);
    };
    await reject();
    await commit(runtime, {kind: "table.rename", tableId: "table-1", name: "Purchases"});
    expect(condition(runtime)).toMatchObject({kind: "customFormula", formula: "=SUM(Purchases[Item])<0"});
    await reject();
    await commit(runtime, write(0, "Product"));
    expect(condition(runtime)).toMatchObject({kind: "customFormula", formula: "=SUM(Purchases[Product])<0"});
    await reject();
    await commit(runtime, {kind: "table.spliceColumns", tableId: "table-1", operation: "delete", index: 0, count: 1});
    expect(condition(runtime)).toMatchObject({kind: "customFormula", formula: "=SUM(#REF!)<0"});
  } finally {runtime.dispose();}
});

it("validates the original table header edit against its rewritten rule before publishing", async () => {
  const runtime = create();
  try {
    await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Item"}, {row: 1, col: 0, input: "1"}]});
    await commit(runtime, {kind: "table.create", sheetId, name: "Orders", start: {row: 0, col: 0}, end: {row: 1, col: 0}});
    await commit(runtime, custom(0, 0, 0, "=SUM(Orders[Item])<0"));
    const before = runtime.snapshot();
    expect(await runtime.execute(write(0, "Product"))).toMatchObject({status: "rejected", code: "dataValidation"});
    expect(runtime.snapshot()).toBe(before);
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.input).toBe("Item");
    expect(runtime.snapshot().tables["table-1"].columns[0]?.name).toBe("Item");
  } finally {runtime.dispose();}
});

it("rewrites original custom validation anchors across insertion renames deletion and reload", async () => {
  const runtime = create();
  try {
    await commit(runtime, {kind: "sheet.create", name: "Sheet2"});
    await commit(runtime, {kind: "cells.write", sheetId: "sheet-2", writes: [{row: 0, col: 0, input: "1"}]});
    await commit(runtime, {kind: "name.setRange", name: "Limit", sheetId: "sheet-2", start: {row: 0, col: 0}, end: {row: 0, col: 0}});
    await commit(runtime, custom(1, 0, 2, "=AND(A2<B2,Limit=Sheet2!A1)"));
    expect(runtime.snapshot().sheet(sheetId).dataValidationRules?.[0]?.id).toBe("rule-1");
    await commit(runtime, {kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "insert", index: 0, count: 1});
    await commit(runtime, {kind: "name.rename", name: "Limit", newName: "RenamedLimit"});
    await commit(runtime, {kind: "sheet.rename", sheetId: "sheet-2", name: "Inputs"});
    expect(condition(runtime)).toEqual({kind: "customFormula", formula: "=AND(A3<B3,RenamedLimit=Inputs!A1)", formulaAnchor: {row: 2, col: 0}});
    await commit(runtime, {kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "delete", index: 2, count: 1});
    const expected = {kind: "customFormula", formula: "=AND(A3<B3,RenamedLimit=Inputs!A2)", formulaAnchor: {row: 2, col: 0}};
    expect(condition(runtime)).toEqual(expected);
    const document = JSON.parse(JSON.stringify(runtime.snapshot().document()));
    expect(document.sheets[sheetId].dataValidationRules[0].condition).toEqual(expected);
    const loaded = loadWorkbookRuntime(document, {formulaFunctionPacks: FULL_PRESET_FORMULA_FUNCTION_PACKS}, () => {});
    if (loaded.status !== "loaded") throw new Error("Expected structural validation reload");
    try {expect(condition(loaded.runtime)).toEqual(expected); expect(loaded.runtime.snapshot().document()).toEqual(document);}
    finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});
