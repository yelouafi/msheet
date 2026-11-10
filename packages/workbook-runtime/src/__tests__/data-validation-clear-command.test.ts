import {expect, it} from "vitest";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "@msheet/workbook-runtime";

const sheetId = "sheet-1";
const range = (start: number, end = start) => ({start: {row: start, col: 0}, end: {row: end, col: 0}});
const definition = {ranges: [range(0, 4)], condition: {kind: "customFormula" as const, formula: "=B1>0", formulaAnchor: {row: 0, col: 0}}, allowBlank: true, invalidBehavior: "reject" as const};

it("clears selected coverage while retaining historical formula semantics and exact history", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 3, col: 1, input: "2"}]});
  await runtime.execute({kind: "dataValidation.create", sheetId, definition});
  await runtime.execute({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "delete", index: 1, count: 1});
  const before = runtime.snapshot().document();
  expect(before.sheets[sheetId].dataValidationRules).toHaveLength(1);
  expect(before.sheets[sheetId].dataValidationRules![0].formulaBindings).toBeUndefined();
  expect(before.sheets[sheetId].dataValidationRules![0].condition).toEqual({kind: "customFormula", formula: "=B1>0", formulaAnchor: {row: 0, col: 0}});
  const cleared = await runtime.execute({kind: "dataValidation.clearRanges", sheetId, ranges: [range(1, 0)]});
  expect(cleared.status).toBe("committed");
  if (cleared.status !== "committed") throw new Error("Expected clear commit");
  const after = runtime.snapshot().document(), rules = after.sheets[sheetId].dataValidationRules!;
  expect(rules).toHaveLength(1);
  expect(rules[0].id).toBe(before.sheets[sheetId].dataValidationRules![0].id);
  expect(rules[0].ranges).toEqual([range(2, 3)]);
  expect(rules[0].condition).toEqual(before.sheets[sheetId].dataValidationRules![0].condition);
  const loaded = loadWorkbookRuntime(after, {}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw new Error(loaded.message);
  expect((await loaded.runtime.execute({kind: "cells.write", sheetId, writes: [{row: 2, col: 0, input: "ok"}]})).status).toBe("committed");
  expect((await loaded.runtime.execute({kind: "cells.write", sheetId, writes: [{row: 3, col: 0, input: "bad"}]})).status).toBe("rejected");
  expect((await loaded.runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "free"}]})).status).toBe("committed");
  await runtime.restore(cleared.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
  await runtime.restore(cleared.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
  const stable = runtime.snapshot();
  expect((await runtime.execute({kind: "dataValidation.clearRanges", sheetId, ranges: []})).status).toBe("unchanged");
  expect((await runtime.execute({kind: "dataValidation.clearRanges", sheetId, ranges: [range(8)]})).status).toBe("unchanged");
  expect(runtime.snapshot()).toBe(stable);
});

it("rejects malformed, protected and failed-batch clears without publication", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "dataValidation.create", sheetId, definition});
  const before = runtime.snapshot(); let publications = 0; runtime.subscribe(() => publications++);
  for (const ranges of [null, [null], [range(-1)], [range(1048576)], [range(0.5)], [{...range(0), sheet: "Other"}]]) {
    expect((await runtime.execute({kind: "dataValidation.clearRanges", sheetId, ranges} as unknown as WorkbookCommand)).status).toBe("rejected");
  }
  expect((await runtime.execute({kind: "dataValidation.clearRanges", sheetId: "__proto__", ranges: []})).status).toBe("rejected");
  expect((await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "dataValidation.clearRanges", sheetId, ranges: [range(0, 4)]},
    {kind: "dataValidation.remove", sheetId, ruleIds: ["missing"]},
  ]})).status).toBe("rejected");
  expect(runtime.snapshot()).toBe(before); expect(publications).toBe(0);
  await runtime.execute({kind: "sheet.protect", sheetId, definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, formatCells: true}}});
  const protectedSnapshot = runtime.snapshot();
  expect((await runtime.execute({kind: "dataValidation.clearRanges", sheetId, ranges: [range(0)]})).status).toBe("rejected");
  expect(runtime.snapshot()).toBe(protectedSnapshot);
});

it("charges range work to the transaction budget and leaves identities untouched", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "dataValidation.create", sheetId, definition});
  const loaded = loadWorkbookRuntime(runtime.snapshot().document(), {calculationLimits: {maxMaterializedCells: 20}}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw new Error(loaded.message);
  const before = loaded.runtime.snapshot();
  expect(await loaded.runtime.execute({kind: "dataValidation.clearRanges", sheetId, ranges: Array.from({length: 21}, () => range(0))})).toMatchObject({status: "rejected", code: "calculationLimit"});
  expect(loaded.runtime.snapshot()).toBe(before);
  await runtime.execute({kind: "dataValidation.clearRanges", sheetId, ranges: [range(0, 4)]});
  await runtime.execute({kind: "dataValidation.create", sheetId, definition});
  expect(runtime.snapshot().document().sheets[sheetId].dataValidationRules![0].id).toBe("rule-2");
});
