import {afterEach, expect, it} from "vitest";
import type {DataValidationCondition} from "@msheet/core/types";
import {createWorkbookRuntime, type WorkbookRuntime, type WorkbookCommand} from "../index";

const sheetId = "sheet-1", runtimes: WorkbookRuntime[] = [];
const area = (row: number, last = row) => ({start: {row, col: 0}, end: {row: last, col: 0}});
const sort = {kind: "range.sort" as const, sheetId, range: area(0, 3), hasHeaders: false,
  keys: [{kind: "value" as const, col: 0, order: "asc" as const}]};
afterEach(() => {for (const runtime of runtimes.splice(0)) runtime.dispose();});
function fixture() {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {}); runtimes.push(runtime); return runtime;
}
async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const result = await runtime.execute(command);
  expect(result.status, JSON.stringify(result)).toBe("committed");
  if (result.status !== "committed") throw Error(JSON.stringify(result));
  return result;
}
const values = (runtime: WorkbookRuntime) => [0, 1, 2, 3].map(row => runtime.snapshot().cell(sheetId, {row, col: 0})?.value);

it("dvl c P6d keeps distinct reject lists and absence in place while bold moves with values", async () => {
  const runtime = fixture();
  await commit(runtime, {kind: "cells.write", sheetId, writes: ["c", "b", "a", "d"].map((input, row) => ({row, col: 0, input}))});
  await commit(runtime, {kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {bold: true}}]});
  for (const [row, condition] of [
    [0, {kind: "list", source: {kind: "literal", values: ["x1", "x2"]}}],
    [1, {kind: "list", source: {kind: "literal", values: ["y1", "y2"]}}],
    [2, {kind: "list", source: {kind: "reference", formula: "=$H$1:$H$3"}, formulaAnchor: {row: 2, col: 0}}],
  ] as const) await commit(runtime, {kind: "dataValidation.create", sheetId, definition: {
    ranges: [area(row)], condition, allowBlank: true, invalidBehavior: "reject",
  }});
  const before = runtime.snapshot().document(), rules = before.sheets[sheetId].dataValidationRules;
  const result = await commit(runtime, sort);
  expect(values(runtime)).toEqual(["a", "b", "c", "d"]);
  expect(runtime.snapshot().document().sheets[sheetId].dataValidationRules).toBe(rules); expect(rules).toHaveLength(3);
  expect([0, 1, 2, 3].map(row => runtime.snapshot().dataValidation(sheetId, {row, col: 0})?.rule.condition ?? null)).toEqual([
    {kind: "list", source: {kind: "literal", values: ["x1", "x2"]}},
    {kind: "list", source: {kind: "literal", values: ["y1", "y2"]}},
    {kind: "list", source: {kind: "reference", formula: "=$H$1:$H$3"}, formulaAnchor: {row: 2, col: 0}}, null,
  ]);
  expect(runtime.snapshot().cell(sheetId, {row: 2, col: 0})?.format?.bold).toBe(true);
  expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.format?.bold).toBeUndefined();
  expect(result).not.toHaveProperty("validation");
  const after = runtime.snapshot().document();
  await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
  await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
});

it("table sort retains a reject list rule document and reference while moving body values", async () => {
  const runtime = fixture();
  await commit(runtime, {kind: "cells.write", sheetId, writes: ["Header", "c", "b", "a"].map((input, row) => ({row, col: 0, input}))});
  await commit(runtime, {kind: "table.create", sheetId, ...area(0, 3), name: "Items"});
  await commit(runtime, {kind: "dataValidation.create", sheetId, definition: {ranges: [area(1)],
    condition: {kind: "list", source: {kind: "literal", values: ["c"]}}, allowBlank: true, invalidBehavior: "reject"}});
  const rules = runtime.snapshot().document().sheets[sheetId].dataValidationRules, bytes = JSON.stringify(rules);
  const result = await commit(runtime, {kind: "table.sort", tableId: "table-1", keys: sort.keys});
  expect(values(runtime)).toEqual(["Header", "a", "b", "c"]);
  expect(runtime.snapshot().document().sheets[sheetId].dataValidationRules).toBe(rules); expect(rules).toHaveLength(1);
  expect(JSON.stringify(runtime.snapshot().document().sheets[sheetId].dataValidationRules)).toBe(bytes);
  expect(result).not.toHaveProperty("validation");
});

it("table sort preserves structurally bound relative validation programs", async () => {
  const runtime = fixture();
  await commit(runtime, {kind: "cells.write", sheetId, writes: ["Header", "4", "3", "2"].map((input, row) => ({row, col: 0, input}))});
  await commit(runtime, {kind: "table.create", sheetId, ...area(0, 3), name: "BoundItems"});
  await commit(runtime, {kind: "dataValidation.create", sheetId, definition: {ranges: [area(1, 3)],
    condition: {kind: "number", mode: "wholeNumber", operator: "greaterThan", operand: {kind: "formula", formula: "=B2"}, formulaAnchor: {row: 1, col: 0}},
    allowBlank: true, invalidBehavior: "reject"}});
  await commit(runtime, {kind: "range.shiftCells", sheetId, axis: "row", operation: "insert", range: area(2)});
  const before = runtime.snapshot().document(), rules = before.sheets[sheetId].dataValidationRules, bytes = JSON.stringify(rules);
  expect(before.tables["table-1"].range).toEqual(area(0, 4));
  expect(rules).toHaveLength(1);
  expect(rules![0].formulaBindings).toHaveLength(1);
  expect(rules![0].formulaBindings![0].bindings.map(binding => ({range: binding.range, formula: binding.basis.formula, anchor: binding.basis.anchor}))).toEqual([
    {range: area(1, 2), formula: "=B2", anchor: {row: 1, col: 0}},
    {range: area(3, 4), formula: "=B3", anchor: {row: 3, col: 0}},
  ]);
  const result = await commit(runtime, {kind: "table.sort", tableId: "table-1", keys: sort.keys});
  expect([0, 1, 2, 3, 4].map(row => runtime.snapshot().cell(sheetId, {row, col: 0})?.value)).toEqual([
    "Header", {kind: "number", value: 2}, {kind: "number", value: 3}, {kind: "number", value: 4}, undefined,
  ]);
  expect(runtime.snapshot().document().sheets[sheetId].dataValidationRules).toBe(rules);
  expect(JSON.stringify(runtime.snapshot().document().sheets[sheetId].dataValidationRules)).toBe(bytes);
  const after = runtime.snapshot().document();
  await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
  await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
});

const conditions: {family: string; condition: DataValidationCondition}[] = [
  ...(["wholeNumber", "decimal", "date", "time", "textLength"] as const).map(mode => ({family: mode,
    condition: {kind: "number" as const, mode, operator: "greaterThan" as const, operand: {kind: "formula" as const, formula: "=B1"}, formulaAnchor: {row: 0, col: 0}}})),
  {family: "custom formula", condition: {kind: "customFormula", formula: "=A1>B1", formulaAnchor: {row: 0, col: 0}}},
  {family: "named range", condition: {kind: "list", source: {kind: "namedRange", name: "Choices"}}},
];
it.each(conditions)("sort leaves $family rules and formula bindings byte-identical", async ({condition}) => {
  const runtime = fixture();
  await commit(runtime, {kind: "cells.write", sheetId, writes: ["4", "3", "2", "1"].map((input, row) => ({row, col: 0, input}))});
  await commit(runtime, {kind: "name.setRange", name: "Choices", sheetId, start: {row: 0, col: 7}, end: {row: 2, col: 7}});
  await commit(runtime, {kind: "dataValidation.create", sheetId, definition: {ranges: [area(0, 2)], condition, allowBlank: true, invalidBehavior: "reject"}});
  // Insert only in A to materialize nonuniform relative formula programs.
  await commit(runtime, {kind: "range.shiftCells", sheetId, axis: "row", operation: "insert", range: area(1)});
  const rules = runtime.snapshot().document().sheets[sheetId].dataValidationRules, bytes = JSON.stringify(rules);
  expect(rules).toHaveLength(1);
  if (condition.kind !== "list") expect(rules![0].formulaBindings).toHaveLength(1);
  await commit(runtime, sort);
  expect(values(runtime)).toEqual([{kind: "number", value: 2}, {kind: "number", value: 3}, {kind: "number", value: 4}, undefined]);
  expect(runtime.snapshot().document().sheets[sheetId].dataValidationRules).toBe(rules);
  expect(JSON.stringify(runtime.snapshot().document().sheets[sheetId].dataValidationRules)).toBe(bytes);
});

it("sort retains invalid text at a checkbox cell without validating moved values", async () => {
  const runtime = fixture();
  await commit(runtime, {kind: "cells.write", sheetId, writes: ["TRUE", "z", "FALSE", "a"].map((input, row) => ({row, col: 0, input}))});
  await commit(runtime, {kind: "dataValidation.create", sheetId, definition: {ranges: [area(0), area(2)],
    condition: {kind: "boolean"}, presentation: {kind: "checkbox"}, allowBlank: true, invalidBehavior: "reject"}});
  const rules = runtime.snapshot().document().sheets[sheetId].dataValidationRules;
  await commit(runtime, sort);
  expect(rules).toHaveLength(1); expect(runtime.snapshot().document().sheets[sheetId].dataValidationRules).toBe(rules);
  expect(values(runtime)).toEqual(["a", "z", false, true]);
  expect([0, 1, 2, 3].map(row => runtime.snapshot().dataValidation(sheetId, {row, col: 0})?.rule.presentation ?? null))
    .toEqual([{kind: "checkbox"}, null, {kind: "checkbox"}, null]);
});

it("already sorted values with distinct row rules return unchanged without history", async () => {
  const runtime = fixture();
  await commit(runtime, {kind: "cells.write", sheetId, writes: ["a", "b", "c", "d"].map((input, row) => ({row, col: 0, input}))});
  for (const [row, value] of ["a", "b", "c", "d"].entries()) await commit(runtime, {kind: "dataValidation.create", sheetId,
    definition: {ranges: [area(row)], condition: {kind: "list", source: {kind: "literal", values: [value]}}, allowBlank: true, invalidBehavior: "reject"}});
  const before = runtime.snapshot(); expect(before.document().sheets[sheetId].dataValidationRules).toHaveLength(4);
  const result = await runtime.execute(sort);
  expect(result.status).toBe("unchanged"); expect(result).not.toHaveProperty("commit");
  expect(runtime.snapshot()).toBe(before);
});
