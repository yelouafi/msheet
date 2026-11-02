import { expect, it } from "vitest";
import { createWorkbookRuntime, loadWorkbookRuntime, type DataValidationDefinition } from "../index";
const sheetId = "sheet-1", point = {row: 0, col: 0};
const definition: DataValidationDefinition = {ranges: [{start: point, end: point}], allowBlank: false, invalidBehavior: "reject", condition: {kind: "boolean"}};
const create = () => createWorkbookRuntime({rows: 10, cols: 10}, () => {});
const write = (input: string) => ({kind: "cells.write" as const, sheetId, writes: [{...point, input}]});

it("rejects the entire candidate without publication or history and leaves the command queue usable", async () => {
  const runtime = create();
  await runtime.execute({kind: "dataValidation.create", sheetId, definition});
  const before = runtime.snapshot(); let publications = 0; runtime.subscribe(() => publications++);
  const rejected = await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "sheet.create", name: "Temporary"}, write("bad"),
  ]});
  expect(rejected).toMatchObject({status: "rejected", code: "dataValidation", validation: [{sheetId, row: 0, col: 0, ruleId: "rule-1", behavior: "reject"}]});
  expect(runtime.snapshot()).toBe(before); expect(publications).toBe(0); expect(rejected).not.toHaveProperty("commit");
  const accepted = await runtime.execute(write("TRUE"));
  expect(accepted.status).toBe("committed"); expect(publications).toBe(1);
  if (accepted.status !== "committed") throw new Error("Expected commit");
  expect((await runtime.restore(accepted.commit.history, "undo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(before.document());
});

it("validates final batch values and rules once, including no-op writes and removed rules", async () => {
  const runtime = create();
  await runtime.execute({kind: "dataValidation.create", sheetId, definition});
  expect((await runtime.execute({kind: "workbook.batch", commands: [write("bad"), write("TRUE")]})).status).toBe("committed");
  expect((await runtime.execute({kind: "workbook.batch", commands: [write("bad"), {kind: "dataValidation.remove", sheetId, ruleIds: ["rule-1"]}]})).status).toBe("committed");
  await runtime.execute({kind: "dataValidation.create", sheetId, definition});
  const before = runtime.snapshot();
  expect((await runtime.execute(write("bad"))).status).toBe("rejected"); expect(runtime.snapshot()).toBe(before);
  expect((await runtime.execute({kind: "workbook.batch", commands: [write("bad"), {kind: "sheet.create", name: "Other"}, {kind: "sheet.delete", sheetId}]})).status).toBe("committed");
});

it("uses prospective list sources and numeric/custom formula values regardless of write order", async () => {
  const runtime = create();
  await runtime.execute({kind: "dataValidation.create", sheetId, definition: {...definition,
    condition: {kind: "list", source: {kind: "range", sheetId, range: {start: {row: 0, col: 1}, end: {row: 0, col: 1}}}}}});
  expect((await runtime.execute({kind: "workbook.batch", commands: [write("new"), {kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input: "new"}]}]})).status).toBe("committed");
  await runtime.execute({kind: "dataValidation.update", sheetId, ruleId: "rule-1", definition: {...definition,
    condition: {kind: "customFormula", formula: "=A1<B1", formulaAnchor: point}}});
  expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{...point, input: "=2+3"}, {row: 0, col: 1, input: "6"}]})).status).toBe("committed");
  const before = runtime.snapshot();
  expect((await runtime.execute(write("=10"))).status).toBe("rejected"); expect(runtime.snapshot()).toBe(before);
  await runtime.execute({kind: "dataValidation.update", sheetId, ruleId: "rule-1", definition: {...definition,
    condition: {kind: "number", mode: "decimal", operator: "lessThan", operand: {kind: "formula", formula: "=$B$1"}}}});
  expect((await runtime.execute(write("=3+1"))).status).toBe("committed");
  expect((await runtime.execute(write("=8"))).status).toBe("rejected");
});

it("returns owned warning/allow feedback without storing it in the document or history", async () => {
  for (const invalidBehavior of ["warn", "allow"] as const) {
    const runtime = create();
    await runtime.execute({kind: "dataValidation.create", sheetId, definition: {...definition, invalidBehavior, errorMessage: {title: "Input", message: "Try TRUE"}}});
    const outcome = await runtime.execute(write("bad"));
    expect(outcome.status).toBe("committed");
    expect(outcome.validation).toMatchObject([{behavior: invalidBehavior, message: {message: "Try TRUE"}}]);
    expect(Object.isFrozen(outcome.validation)).toBe(true); expect(Object.isFrozen(outcome.validation?.[0].message)).toBe(true);
    expect(runtime.snapshot().document()).not.toHaveProperty("validation");
    const unchanged = await runtime.execute(write("bad")); expect(unchanged.status).toBe("unchanged"); expect(unchanged.validation).toEqual(outcome.validation);
    if (outcome.status !== "committed") throw new Error("Expected commit");
    const restored = await runtime.restore(outcome.commit.history, "undo"); expect(restored).not.toHaveProperty("validation");
    const loaded = loadWorkbookRuntime(outcome.commit.after.document(), {}, () => {});
    if (loaded.status !== "loaded") throw new Error("Expected load");
    expect((await loaded.runtime.execute(write("still bad"))).validation?.[0].behavior).toBe(invalidBehavior);
  }
});

it("does not retroactively reject existing cells for rule changes or unrelated recalculation", async () => {
  const runtime = create(); await runtime.execute(write("bad"));
  expect((await runtime.execute({kind: "dataValidation.create", sheetId, definition})).status).toBe("committed");
  expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 0, input: "other"}]})).status).toBe("committed");
  expect((await runtime.execute({kind: "workbook.recalculate", mode: "all"})).status).not.toBe("rejected");
  expect((await runtime.execute(write("bad"))).status).toBe("rejected");
});

it("allows spreadsheet formula errors but rejects resource exhaustion without publishing a write", async () => {
  const runtime = create();
  await runtime.execute({kind: "dataValidation.create", sheetId, definition: {...definition,
    condition: {kind: "customFormula", formula: "=1/0", formulaAnchor: point}}});
  expect((await runtime.execute(write("accepted"))).status).toBe("committed");
  await runtime.execute({kind: "dataValidation.update", sheetId, ruleId: "rule-1", definition: {...definition,
    condition: {kind: "customFormula", formula: "=A1:A3", formulaAnchor: point}}});
  // The range holds values: blank rows past the used ones cost nothing.
  await runtime.execute({kind: "cells.write", sheetId, writes: [0, 1, 2].map(row => ({row, col: 0, input: "1"}))});
  const loaded = loadWorkbookRuntime(runtime.snapshot().document(), {calculationLimits: {maxArrayCells: 2}}, () => {});
  if (loaded.status !== "loaded") throw new Error("Expected load");
  const before = loaded.runtime.snapshot(); let publications = 0; loaded.runtime.subscribe(() => publications++);
  expect(await loaded.runtime.execute(write("rejected"))).toMatchObject({status: "rejected", code: "calculationLimit"});
  expect(loaded.runtime.snapshot()).toBe(before); expect(publications).toBe(0);
});

it("rejects false array-valued custom formulas and uses the final candidate's first reference value", async () => {
  const runtime = create();
  await runtime.execute({kind: "dataValidation.create", sheetId, definition: {...definition,
    condition: {kind: "customFormula", formula: "={0,1}", formulaAnchor: point}}});
  const before = runtime.snapshot();
  expect((await runtime.execute(write("bad"))).status).toBe("rejected"); expect(runtime.snapshot()).toBe(before);
  await runtime.execute({kind: "dataValidation.update", sheetId, ruleId: "rule-1", definition: {...definition,
    condition: {kind: "customFormula", formula: "=$B$1:$B$2", formulaAnchor: point}}});
  const batch = (value: string): Parameters<typeof runtime.execute>[0] => ({kind: "workbook.batch", commands: [write("input"),
    {kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input: value}, {row: 1, col: 1, input: "1"}]}]});
  expect((await runtime.execute(batch("0"))).status).toBe("rejected");
  expect((await runtime.execute(batch("1"))).status).toBe("committed");
  expect((await runtime.execute(batch("=1/0"))).status).toBe("committed");
});
