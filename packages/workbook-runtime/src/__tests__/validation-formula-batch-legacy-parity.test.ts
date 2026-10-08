import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, type WorkbookRuntime, type WorkbookCommand, type DataValidationDefinition} from "../index";
const sheetId = "sheet-1";
const range = (first: number, last = first, col = 0) => ({start: {row: first, col}, end: {row: last, col}});
const create = () => createWorkbookRuntime({rows: 20, cols: 8, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
const write = (row: number, input: string): WorkbookCommand => ({kind: "cells.edit", sheetId, row, col: 0, input});
const input = (runtime: WorkbookRuntime, row: number, col = 0) => runtime.snapshot().cell(sheetId, {row, col})?.input;
const numeric = (first: number, last: number, condition: DataValidationDefinition["condition"]): DataValidationDefinition => ({
  ranges: [range(first, last)], allowBlank: false, invalidBehavior: "reject", condition,
});
const custom = (first: number, last: number, formula: string): DataValidationDefinition => numeric(first, last,
  {kind: "customFormula", formula, formulaAnchor: {row: first, col: 0}});
async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const before = runtime.snapshot().document(), result = await runtime.execute(command);
  expect(result.status).toBe("committed");
  if (result.status !== "committed") throw new Error(JSON.stringify(result));
  const after = runtime.snapshot().document();
  await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
  await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
  return result;
}
async function reject(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const before = runtime.snapshot();
  const result = await runtime.execute(command);
  expect(result).toMatchObject({status: "rejected", code: "dataValidation"});
  expect(runtime.snapshot()).toBe(before);
  return result;
}

it("evaluates the original mixed absolute and relative numeric operand at each target", async () => {
  const runtime = create();
  try {
    await commit(runtime, {kind: "cells.editMany", sheetId, writes: [{row: 0, col: 1, input: "2"}, {row: 1, col: 1, input: "5"},
      {row: 2, col: 1, input: "8"}, {row: 0, col: 2, input: "1"}]});
    await commit(runtime, {kind: "dataValidation.create", sheetId, definition: numeric(0, 2,
      {kind: "number", mode: "decimal", operator: "greaterThanOrEqual", operand: {kind: "formula", formula: "=$B1+$C$1"}, formulaAnchor: {row: 0, col: 0}})});
    expect(runtime.snapshot().dataValidation(sheetId, {row: 0, col: 0})?.rule.id).toBe("rule-1");
    await commit(runtime, write(0, "3")); await reject(runtime, write(1, "5"));
    await commit(runtime, write(1, "6")); await commit(runtime, write(2, "9"));
    expect(runtime.snapshot().dataValidation(sheetId, {row: 2, col: 0})?.rule.condition)
      .toMatchObject({operand: {kind: "formula", formula: "=$B1+$C$1"}, formulaAnchor: {row: 0, col: 0}});
  } finally {runtime.dispose();}
});

it("resolves both original numeric bounds against the complete batch", async () => {
  const runtime = create();
  try {
    await commit(runtime, {kind: "dataValidation.create", sheetId, definition: numeric(0, 0,
      {kind: "number", mode: "decimal", operator: "between", operand: {kind: "formula", formula: "=B1"}, operand2: {kind: "formula", formula: "=C1*2"}, formulaAnchor: {row: 0, col: 0}})});
    expect(runtime.snapshot().dataValidation(sheetId, {row: 0, col: 0})?.rule.id).toBe("rule-1");
    await commit(runtime, {kind: "cells.editMany", sheetId, writes: [{row: 0, col: 1, input: "3"}, {row: 0, col: 2, input: "5"}, {row: 0, col: 0, input: "10"}]});
    await reject(runtime, {kind: "cells.editMany", sheetId, writes: [{row: 0, col: 2, input: "4"}, {row: 0, col: 0, input: "9"}]});
    expect(input(runtime, 0, 2)).toBe("5");
  } finally {runtime.dispose();}
});

it("rejects the original malformed error text and range-valued numeric operands", async () => {
  const malformed = create();
  try {
    const before = malformed.snapshot();
    expect((await malformed.execute({kind: "dataValidation.create", sheetId, definition: {...numeric(0, 0,
      {kind: "number", mode: "decimal", operator: "equal", operand: {kind: "formula", formula: "=1+"}}), allowBlank: true}})).status).toBe("rejected");
    expect(malformed.snapshot()).toBe(before);
  } finally {malformed.dispose();}
  for (const [row, formula] of ["=1/0", '=\"text\"', "=B1:C1"].entries()) {
    const runtime = create();
    try {
      await commit(runtime, {kind: "dataValidation.create", sheetId, definition: {...numeric(row, row,
        {kind: "number", mode: "decimal", operator: "equal", operand: {kind: "formula", formula}}), allowBlank: true}});
      expect(runtime.snapshot().dataValidation(sheetId, {row, col: 0})?.rule.id).toBe("rule-1");
      await reject(runtime, write(row, "1"));
    } finally {runtime.dispose();}
  }
});

it("keeps original allow warn and reject numeric behavior atomic in batches", async () => {
  const runtime = create();
  try {
    for (const [row, invalidBehavior] of (["allow", "warn", "reject"] as const).entries()) {
      await commit(runtime, {kind: "dataValidation.create", sheetId, definition: {...numeric(row, row,
        {kind: "number", mode: "wholeNumber", operator: "greaterThan", operand: {kind: "literal", value: 0}}), allowBlank: true, invalidBehavior}});
    }
    const accepted = await commit(runtime, {kind: "cells.editMany", sheetId, writes: [{row: 0, col: 0, input: "-1"}, {row: 1, col: 0, input: "-1"}]});
    expect(accepted.validation?.filter(issue => issue.behavior === "warn")).toMatchObject([{constraint: "wholeNumber", row: 1, col: 0}]);
    expect(input(runtime, 0)).toBe("-1"); expect(input(runtime, 1)).toBe("-1");
    await reject(runtime, {kind: "cells.editMany", sheetId, writes: [{row: 0, col: 0, input: "2"}, {row: 2, col: 0, input: "-1"}]});
    expect(input(runtime, 0)).toBe("-1"); expect(runtime.snapshot().cell(sheetId, {row: 2, col: 0})).toBeUndefined();
  } finally {runtime.dispose();}
});

it("validates the original calculated numeric cell using the complete batch", async () => {
  const runtime = create();
  try {
    await commit(runtime, {kind: "dataValidation.create", sheetId, definition: {...numeric(0, 0,
      {kind: "number", mode: "decimal", operator: "equal", operand: {kind: "literal", value: 4}}), allowBlank: true}});
    await commit(runtime, {kind: "cells.editMany", sheetId, writes: [{row: 0, col: 1, input: "2"}, {row: 0, col: 0, input: "=B1*2"}]});
    expect(input(runtime, 0)).toBe("=B1*2"); expect(input(runtime, 0, 1)).toBe("2");
    await reject(runtime, {kind: "cells.editMany", sheetId, writes: [{row: 0, col: 1, input: "3"}, {row: 0, col: 0, input: "=B1*2"}]});
    expect(input(runtime, 0, 1)).toBe("2");
  } finally {runtime.dispose();}
});

it("shares a captured NOW timestamp between original proposed formulas and bounds", async () => {
  const runtime = create();
  try {
    await commit(runtime, {kind: "dataValidation.create", sheetId, definition: numeric(0, 1,
      {kind: "number", mode: "decimal", operator: "equal", operand: {kind: "formula", formula: "=NOW()"}, formulaAnchor: {row: 0, col: 0}})});
    await commit(runtime, write(0, "=NOW()"));
    await commit(runtime, {kind: "cells.editMany", sheetId, writes: [{row: 1, col: 0, input: "=NOW()"}]});
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.value).toMatchObject({kind: "number"});
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 0})?.value).toEqual(runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.value);
  } finally {runtime.dispose();}
});

it("projects original table expansion and calculated columns before numeric batch validation", async () => {
  const runtime = create();
  try {
    const rows = [["Product", "Qty", "Price", "Amount"], ["Tea", "2", "5"], ["Coffee", "3", "7"]];
    await commit(runtime, {kind: "cells.editMany", sheetId, writes: rows.flatMap((values, row) => values.map((input, col) => ({row, col, input})))});
    await commit(runtime, {kind: "table.create", sheetId, name: "SalesData", start: {row: 0, col: 0}, end: {row: 2, col: 3}});
    expect(runtime.snapshot().tables["table-1"]).toBeDefined();
    await commit(runtime, {kind: "cells.edit", sheetId, row: 1, col: 3, input: "=[@Qty]*[@Price]"});
    await commit(runtime, {kind: "dataValidation.create", sheetId, definition: {ranges: [range(3, 3, 3)], allowBlank: true, invalidBehavior: "reject",
      condition: {kind: "number", mode: "decimal", operator: "equal", operand: {kind: "literal", value: 24}}}});
    expect(runtime.snapshot().dataValidation(sheetId, {row: 3, col: 3})?.rule.id).toBe("rule-1");
    await commit(runtime, {kind: "cells.editMany", sheetId, writes: ["Cake", "4", "6", "=[@Qty]*[@Price]"].map((input, col) => ({row: 3, col, input}))});
    expect(runtime.snapshot().tables["table-1"].range.end).toEqual({row: 3, col: 3});
    expect(runtime.snapshot().cell(sheetId, {row: 3, col: 3})?.value).toEqual({kind: "number", value: 24});
  } finally {runtime.dispose();}
});

it("evaluates the original relative custom formula against each proposed cell", async () => {
  const runtime = create();
  try {
    await commit(runtime, {kind: "cells.editMany", sheetId, writes: [5, 10, 15].map((value, row) => ({row, col: 1, input: String(value)}))});
    await commit(runtime, {kind: "dataValidation.create", sheetId, definition: custom(0, 2, "=A1<B1")});
    expect(runtime.snapshot().dataValidation(sheetId, {row: 0, col: 0})?.rule.id).toBe("rule-1");
    await commit(runtime, write(0, "4"));
    expect((await reject(runtime, write(1, "11"))).validation).toMatchObject([{constraint: "customFormula", behavior: "reject"}]);
    await commit(runtime, write(1, "9")); await commit(runtime, write(2, "14"));
    expect(runtime.snapshot().dataValidation(sheetId, {row: 2, col: 0})?.rule.condition)
      .toEqual({kind: "customFormula", formula: "=A1<B1", formulaAnchor: {row: 0, col: 0}});
  } finally {runtime.dispose();}
});

it("preserves original custom-formula truth error and allow-blank semantics", async () => {
  const runtime = create();
  try {
    for (const [row, formula] of ["=TRUE", "=1", "=FALSE", "=0", "=1/0", '=\"ok\"'].entries()) {
      await commit(runtime, {kind: "dataValidation.create", sheetId, definition: custom(row, row, formula)});
      expect(runtime.snapshot().dataValidation(sheetId, {row, col: 0})?.rule.id).toBe(`rule-${row + 1}`);
    }
    for (const row of [0, 1, 4, 5]) await commit(runtime, write(row, "x"));
    for (const row of [2, 3]) await reject(runtime, write(row, "x"));
    await commit(runtime, {kind: "dataValidation.create", sheetId, definition: {...custom(6, 6, '=A7<>""'), allowBlank: true}});
    expect(runtime.snapshot().dataValidation(sheetId, {row: 6, col: 0})?.rule.id).toBe("rule-7");
    expect((await runtime.execute(write(6, ""))).status).toBe("unchanged");
    await commit(runtime, {kind: "dataValidation.create", sheetId, definition: custom(7, 7, '=A8<>""')});
    expect(runtime.snapshot().dataValidation(sheetId, {row: 7, col: 0})?.rule.id).toBe("rule-8");
    await reject(runtime, write(7, ""));
    const before = runtime.snapshot();
    expect((await runtime.execute({kind: "dataValidation.create", sheetId, definition: {...custom(8, 8, "=1+"), allowBlank: true}})).status).toBe("rejected");
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});

it("validates the original custom-formula batch atomically with warn and allow overrides", async () => {
  const runtime = create();
  try {
    await commit(runtime, {kind: "dataValidation.create", sheetId, definition: custom(0, 2, "=A1<=B1")});
    expect(runtime.snapshot().dataValidation(sheetId, {row: 0, col: 0})?.rule.id).toBe("rule-1");
    await commit(runtime, {kind: "cells.editMany", sheetId, writes: [{row: 0, col: 1, input: "5"}, {row: 0, col: 0, input: "5"}]});
    await reject(runtime, {kind: "cells.editMany", sheetId, writes: [{row: 0, col: 1, input: "4"}, {row: 0, col: 0, input: "5"}]});
    expect(input(runtime, 0, 1)).toBe("5");
    for (const [row, invalidBehavior] of [[1, "warn"], [2, "allow"]] as const) {
      await commit(runtime, {kind: "dataValidation.apply", sheetId, definition: {...custom(row, row, "=FALSE"), allowBlank: true, invalidBehavior}});
    }
    const accepted = await commit(runtime, {kind: "cells.editMany", sheetId, writes: [{row: 1, col: 0, input: "warn"}, {row: 2, col: 0, input: "allow"}]});
    expect(accepted.validation?.filter(issue => issue.behavior === "warn")).toMatchObject([{constraint: "customFormula", row: 1, col: 0}]);
  } finally {runtime.dispose();}
});

it("settles original table auto-expansion before direct custom-formula validation", async () => {
  const runtime = create();
  try {
    await commit(runtime, {kind: "cells.editMany", sheetId, writes: [{row: 0, col: 0, input: "Qty"}, {row: 0, col: 1, input: "Amount"}, {row: 1, col: 0, input: "1"}]});
    await commit(runtime, {kind: "table.create", sheetId, name: "Orders", start: {row: 0, col: 0}, end: {row: 1, col: 1}});
    expect(runtime.snapshot().tables["table-1"]).toBeDefined();
    await commit(runtime, {kind: "cells.edit", sheetId, row: 1, col: 1, input: "=[@Qty]*2"});
    await commit(runtime, {kind: "dataValidation.create", sheetId, definition: custom(2, 2, "=B3=4")});
    expect(runtime.snapshot().dataValidation(sheetId, {row: 2, col: 0})?.rule.id).toBe("rule-1");
    await commit(runtime, write(2, "2"));
    expect(runtime.snapshot().tables["table-1"].range.end).toEqual({row: 2, col: 1});
    expect(input(runtime, 2)).toBe("2");
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 1})).toMatchObject({input: "=[@Qty]*2", value: {kind: "number", value: 4}});
  } finally {runtime.dispose();}
});
