import {expect, it} from "vitest";
import {buildDateSerial, buildTimeSerial} from "@msheet/core/temporal";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime, type WorkbookCommand, type DataValidationDefinition} from "../index";
const sheetId = "sheet-1";
const range = (first: number, last = first, col = 0) => ({start: {row: first, col}, end: {row: last, col}});
const create = () => createWorkbookRuntime({rows: 20, cols: 8}, () => {});
const list = (first: number, last: number, values: string[]): DataValidationDefinition => ({ranges: [range(first, last)],
  condition: {kind: "list", source: {kind: "literal", values}}, allowBlank: true, invalidBehavior: "reject"});
const write = (row: number, input: string): WorkbookCommand => ({kind: "cells.write", sheetId, writes: [{row, col: 0, input}]});
async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const before = runtime.snapshot().document(), result = await runtime.execute(command);
  expect(result.status).toBe("committed");
  if (result.status !== "committed") throw new Error(JSON.stringify(result));
  const after = runtime.snapshot().document();
  await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
  await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
}
const read = (runtime: WorkbookRuntime, row: number) => runtime.snapshot().dataValidation(sheetId, {row, col: 0});
function reload(runtime: WorkbookRuntime) {
  const document = JSON.parse(JSON.stringify(runtime.snapshot().document())), loaded = loadWorkbookRuntime(document, {}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw new Error("Expected reload");
  expect(loaded.runtime.snapshot().document()).toEqual(document);
  return loaded.runtime;
}

it("enforces the original literal list through direct and atomic batch writes", async () => {
  const runtime = create();
  try {
    await commit(runtime, {kind: "dataValidation.create", sheetId, definition: list(0, 2, ["North", "South"])});
    expect(read(runtime, 0)?.rule.id).toBe("rule-1");
    await commit(runtime, write(0, "North"));
    expect(await runtime.execute(write(1, "West"))).toMatchObject({status: "rejected", code: "dataValidation",
      validation: [{row: 1, col: 0, ruleId: "rule-1"}]});
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 0})).toBeUndefined();
    const before = runtime.snapshot();
    expect(await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "South"}, {row: 2, col: 0, input: "West"}]}))
      .toMatchObject({status: "rejected", code: "dataValidation"});
    expect(runtime.snapshot()).toBe(before);
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.input).toBe("North");
  } finally {runtime.dispose();}
});

it("keeps whitespace distinct from blank across original non-length validation modes", async () => {
  const runtime = create();
  try {
    await commit(runtime, {kind: "dataValidation.create", sheetId, definition: list(0, 0, ["North"])});
    expect(read(runtime, 0)?.rule.id).toBe("rule-1");
    expect(await runtime.execute(write(0, "   "))).toMatchObject({status: "rejected", code: "dataValidation"});
    await commit(runtime, {kind: "dataValidation.create", sheetId, definition: {
      ranges: [range(1)], condition: {kind: "boolean"}, presentation: {kind: "checkbox"}, allowBlank: true, invalidBehavior: "reject",
    }});
    expect(read(runtime, 1)?.rule.id).toBe("rule-2");
    expect(await runtime.execute(write(1, "   "))).toMatchObject({status: "rejected", code: "dataValidation"});
    const numeric = [{mode: "wholeNumber", value: 1}, {mode: "decimal", value: 1},
      {mode: "date", value: buildDateSerial(2026, 7, 8)}, {mode: "time", value: buildTimeSerial(12, 0, 0)}] as const;
    for (const [index, item] of numeric.entries()) {
      const row = index + 2;
      await commit(runtime, {kind: "dataValidation.create", sheetId, definition: {ranges: [range(row)], allowBlank: true, invalidBehavior: "reject",
        condition: {kind: "number", mode: item.mode, operator: "equal", operand: {kind: "literal", value: item.value}},
      }});
      expect(read(runtime, row)?.rule.id).toBe(`rule-${index + 3}`);
      expect(await runtime.execute(write(row, "   "))).toMatchObject({status: "rejected", code: "dataValidation"});
      expect(runtime.snapshot().cell(sheetId, {row, col: 0})).toBeUndefined();
    }
    expect((await runtime.execute(write(0, ""))).status).toBe("unchanged");
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})).toBeUndefined();
  } finally {runtime.dispose();}
});

it("subtracts replaced list coverage and preserves the surrounding original rule", async () => {
  const runtime = create();
  try {
    await commit(runtime, {kind: "dataValidation.apply", sheetId, definition: list(0, 4, ["Old"])});
    await commit(runtime, {kind: "dataValidation.apply", sheetId, definition: list(2, 2, ["New"])});
    for (const row of [0, 4]) expect(read(runtime, row)?.rule.condition).toEqual({kind: "list", source: {kind: "literal", values: ["Old"]}});
    expect(read(runtime, 2)?.rule.condition).toEqual({kind: "list", source: {kind: "literal", values: ["New"]}});
    await commit(runtime, {kind: "dataValidation.clearRanges", sheetId, ranges: [range(2)]});
    expect(read(runtime, 2)).toBeNull();
    for (const row of [0, 4]) expect(read(runtime, row)?.list).toEqual({values: ["Old"]});
  } finally {runtime.dispose();}
});

it("commits a partial clear while keeping both surviving list-rule fragments", async () => {
  const runtime = create();
  try {
    await commit(runtime, {kind: "dataValidation.create", sheetId, definition: list(0, 4, ["Allowed"])});
    await commit(runtime, {kind: "dataValidation.clearRanges", sheetId, ranges: [range(2)]});
    expect(read(runtime, 2)).toBeNull();
    expect(read(runtime, 0)).not.toBeNull(); expect(read(runtime, 4)).not.toBeNull();
  } finally {runtime.dispose();}
});

it("preserves original list values and moved coverage through insertion and JSON loading", async () => {
  const runtime = create();
  try {
    await commit(runtime, {kind: "dataValidation.create", sheetId, definition: list(2, 4, ["Open", "Closed"])});
    await commit(runtime, {kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "insert", index: 1, count: 1});
    expect(runtime.snapshot().sheet(sheetId).dataValidationRules![0].ranges).toEqual([range(3, 5)]);
    const restored = reload(runtime);
    try {expect(restored.snapshot().document().sheets[sheetId].dataValidationRules).toMatchObject([
      {id: "rule-1", condition: {kind: "list", source: {kind: "literal", values: ["Open", "Closed"]}}, ranges: [range(3, 5)]},
    ]);} finally {restored.dispose();}
  } finally {runtime.dispose();}
});

it("resolves the original range list live with formatted ordered nonblank unique values", async () => {
  const runtime = create();
  try {
    await commit(runtime, {kind: "cells.write", sheetId, writes: [
      {row: 0, col: 3, input: "North"}, {row: 1, col: 3, input: "north"}, {row: 2, col: 3, input: ""},
      {row: 3, col: 3, input: "0.25"}, {row: 0, col: 4, input: "FormulaOption"}, {row: 4, col: 3, input: "=E1"},
    ]});
    await commit(runtime, {kind: "cells.format", sheetId, writes: [{row: 3, col: 3, format: {displayFormat: "0%"}}]});
    await commit(runtime, {kind: "dataValidation.create", sheetId, definition: {ranges: [range(0)], allowBlank: true, invalidBehavior: "reject",
      condition: {kind: "list", source: {kind: "reference", formula: "=$D$1:$D$5"}, formulaAnchor: {row: 0, col: 0}},
    }});
    expect(read(runtime, 0)?.rule.id).toBe("rule-1");
    const before = runtime.snapshot();
    expect(before.dataValidation(sheetId, {row: 0, col: 0})?.list).toEqual({values: ["North", "25%", "FormulaOption"]});
    await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 0, col: 3, input: "South"}]});
    expect(read(runtime, 0)?.list).toEqual({values: ["South", "north", "25%", "FormulaOption"]});
    expect(before.dataValidation(sheetId, {row: 0, col: 0})?.list).toEqual({values: ["North", "25%", "FormulaOption"]});
    await commit(runtime, write(0, "South"));
    expect(await runtime.execute(write(0, "West"))).toMatchObject({status: "rejected", code: "dataValidation"});
  } finally {runtime.dispose();}
});

it("keeps original empty and missing-name list rules durable with source errors", async () => {
  const runtime = create();
  try {
    await commit(runtime, {kind: "dataValidation.create", sheetId, definition: {ranges: [range(0)], allowBlank: true, invalidBehavior: "reject",
      condition: {kind: "list", source: {kind: "reference", formula: "=$D$11:$D$13"}, formulaAnchor: {row: 0, col: 0}},
    }});
    expect(read(runtime, 0)?.rule.id).toBe("rule-1");
    expect(read(runtime, 0)?.list).toEqual({values: [], error: "empty"});
    const empty = runtime.snapshot();
    expect(await runtime.execute(write(0, "Anything"))).toMatchObject({status: "rejected", code: "dataValidation", validation: [{sourceError: "empty"}]});
    expect(runtime.snapshot()).toBe(empty);
    expect(read(runtime, 0)).not.toBeNull();
    await commit(runtime, {kind: "dataValidation.create", sheetId, definition: {ranges: [range(1)], allowBlank: true, invalidBehavior: "reject",
      condition: {kind: "list", source: {kind: "namedRange", name: "MissingOptions"}},
    }});
    expect(read(runtime, 1)?.rule.id).toBe("rule-2");
    expect(read(runtime, 1)?.list).toEqual({values: [], error: "missingNamedRange"});
    const missing = runtime.snapshot();
    expect(await runtime.execute(write(1, "Anything"))).toMatchObject({status: "rejected", code: "dataValidation", validation: [{sourceError: "missingNamedRange"}]});
    expect(runtime.snapshot()).toBe(missing);
    expect(runtime.snapshot().document().sheets[sheetId].dataValidationRules).toHaveLength(2);
    const restored = reload(runtime); restored.dispose();
  } finally {runtime.dispose();}
});

it("tracks the original local range and named list through structural edits resize and rename", async () => {
  const runtime = create();
  try {
    await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 0, col: 3, input: "One"}, {row: 1, col: 3, input: "Two"}]});
    await commit(runtime, {kind: "dataValidation.create", sheetId, definition: {ranges: [range(5)], allowBlank: true, invalidBehavior: "reject",
      condition: {kind: "list", source: {kind: "reference", formula: "=$D$1:$D$2"}, formulaAnchor: {row: 5, col: 0}},
    }});
    await commit(runtime, {kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "insert", index: 0, count: 1});
    expect(read(runtime, 6)?.rule.condition).toEqual({kind: "list", source: {kind: "reference", formula: "=$D$2:$D$3"}, formulaAnchor: {row: 6, col: 0}});
    await commit(runtime, {kind: "name.setRange", name: "Choices", sheetId, start: {row: 1, col: 3}, end: {row: 2, col: 3}});
    await commit(runtime, {kind: "dataValidation.create", sheetId, definition: {ranges: [range(7)], allowBlank: true, invalidBehavior: "reject",
      condition: {kind: "list", source: {kind: "namedRange", name: "Choices"}},
    }});
    await commit(runtime, {kind: "name.rename", name: "Choices", newName: "RenamedChoices"});
    expect(read(runtime, 7)?.rule.condition).toEqual({kind: "list", source: {kind: "namedRange", name: "RenamedChoices"}});
    await commit(runtime, {kind: "name.setRange", name: "RenamedChoices", sheetId, start: {row: 1, col: 3}, end: {row: 3, col: 3}});
    expect(read(runtime, 7)?.list).toEqual({values: ["One", "Two"]});
    const restored = reload(runtime);
    try {expect(restored.snapshot().document().sheets[sheetId].dataValidationRules).toMatchObject([
      {condition: {source: {kind: "reference", formula: "=$D$2:$D$3"}}}, {condition: {source: {kind: "namedRange", name: "RenamedChoices"}}},
    ]);} finally {restored.dispose();}
  } finally {runtime.dispose();}
});

it("tracks the original other-sheet range list through row insertion", async () => {
  const runtime = create();
  try {
    await commit(runtime, {kind: "sheet.create", name: "Sheet2"});
    await commit(runtime, {kind: "cells.write", sheetId: "sheet-2", writes: [{row: 0, col: 0, input: "One"}, {row: 1, col: 0, input: "Two"}]});
    await commit(runtime, {kind: "dataValidation.create", sheetId, definition: {ranges: [range(0)], allowBlank: true, invalidBehavior: "reject",
      condition: {kind: "list", source: {kind: "reference", formula: "=Sheet2!$A$1:$A$2"}, formulaAnchor: {row: 0, col: 0}},
    }});
    await commit(runtime, {kind: "sheet.spliceAxis", sheetId: "sheet-2", axis: "row", operation: "insert", index: 0, count: 1});
    expect(read(runtime, 0)?.rule.condition).toEqual({kind: "list", source: {kind: "reference", formula: "=Sheet2!$A$2:$A$3"}, formulaAnchor: {row: 0, col: 0}});
    expect(read(runtime, 0)?.list).toEqual({values: ["One", "Two"]});
  } finally {runtime.dispose();}
});

it("keeps the original deleted list source broken through validation and JSON loading", async () => {
  const runtime = create();
  try {
    await commit(runtime, {kind: "sheet.create", name: "Sheet2"});
    await commit(runtime, {kind: "cells.write", sheetId: "sheet-2", writes: [{row: 0, col: 0, input: "One"}, {row: 1, col: 0, input: "Two"}]});
    await commit(runtime, {kind: "dataValidation.create", sheetId, definition: {ranges: [range(0)], allowBlank: true, invalidBehavior: "reject",
      condition: {kind: "list", source: {kind: "reference", formula: "=Sheet2!$A$1:$A$2"}, formulaAnchor: {row: 0, col: 0}},
    }});
    await commit(runtime, {kind: "sheet.spliceAxis", sheetId: "sheet-2", axis: "row", operation: "delete", index: 0, count: 2});
    const condition = {kind: "list", source: {kind: "reference", formula: "=#REF!"}, formulaAnchor: {row: 0, col: 0}};
    expect(read(runtime, 0)?.rule.condition).toEqual(condition);
    expect(read(runtime, 0)?.list).toEqual({values: [], error: "deletedRange"});
    expect(await runtime.execute(write(0, "One"))).toMatchObject({status: "rejected", code: "dataValidation", validation: [{sourceError: "deletedRange"}]});
    const restored = reload(runtime);
    try {expect(restored.snapshot().document().sheets[sheetId].dataValidationRules![0].condition).toEqual(condition);}
    finally {restored.dispose();}
  } finally {runtime.dispose();}
});
