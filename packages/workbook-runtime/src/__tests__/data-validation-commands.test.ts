import { expect, it } from "vitest";
import { createWorkbookRuntime, loadWorkbookRuntime } from "@msheet/workbook-runtime";

const definition = (): Omit<import("@msheet/core/types").DataValidationRule, "id"> => ({ranges: [{start: {row: 1, col: 0}, end: {row: 3, col: 0}}],
  condition: {kind: "boolean"}, invalidBehavior: "reject", allowBlank: true});
const rules = (runtime: ReturnType<typeof createWorkbookRuntime>) => runtime.snapshot().document().sheets["sheet-1"].dataValidationRules!;

it("creates owned ordered rules, replaces definitions without changing identity, and restores exact documents", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {}), input = definition();
  const created = await runtime.execute({kind: "dataValidation.create", sheetId: "sheet-1", definition: input});
  expect(created.status).toBe("committed");
  input.allowBlank = false;
  expect(rules(runtime)[0]).toMatchObject({id: "rule-1", allowBlank: true});
  const second = {...definition(), condition: {kind: "list" as const, source: {kind: "literal" as const, values: ["A", "B", "A"]}}};
  await runtime.execute({kind: "dataValidation.create", sheetId: "sheet-1", definition: second});
  const before = runtime.snapshot().document();
  const update = await runtime.execute({kind: "dataValidation.update", sheetId: "sheet-1", ruleId: "rule-1", definition: {...definition(), allowBlank: false}});
  expect(update.status).toBe("committed"); expect(rules(runtime).map(rule => rule.id)).toEqual(["rule-1", "rule-2"]);
  if (update.status !== "committed") throw new Error("Expected commit");
  const after = runtime.snapshot().document();
  await runtime.restore(update.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
  await runtime.restore(update.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
  expect((await runtime.execute({kind: "dataValidation.update", sheetId: "sheet-1", ruleId: "rule-1", definition: {...definition(), allowBlank: false}})).status).toBe("unchanged");
  expect((await runtime.execute({kind: "dataValidation.remove", sheetId: "sheet-1", ruleIds: ["rule-1"]})).status).toBe("committed");
  expect(rules(runtime).map(rule => rule.id)).toEqual(["rule-2"]);
  const loaded = loadWorkbookRuntime(runtime.snapshot().document(), {}, () => {});
  if (loaded.status !== "loaded") throw new Error(loaded.message);
  expect(loaded.runtime.snapshot().document()).toEqual(runtime.snapshot().document());
});

it("shares provisional rule IDs with conditional formatting and rolls back failed batches", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {}), before = runtime.snapshot();
  const failed = await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "dataValidation.create", sheetId: "sheet-1", definition: definition()},
    {kind: "dataValidation.update", sheetId: "sheet-1", ruleId: "missing", definition: definition()},
  ]});
  expect(failed.status).toBe("rejected"); expect(runtime.snapshot()).toBe(before);
  await runtime.execute({kind: "conditionalFormat.create", sheetId: "sheet-1", definition: {ranges: definition().ranges,
    condition: {type: "blank", operator: "blank"}, format: {bold: true}}});
  await runtime.execute({kind: "dataValidation.create", sheetId: "sheet-1", definition: definition()});
  expect(rules(runtime)[0].id).toBe("rule-2");
});

it("supports numeric/custom formulas and rejects malformed geometry or invalid reference sources", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  for (const condition of [
    {kind: "number" as const, mode: "wholeNumber" as const, operator: "greaterThan" as const, operand: {kind: "literal" as const, value: 3}},
    {kind: "customFormula" as const, formula: "=A2>0", formulaAnchor: {row: 1, col: 0}},
    {kind: "list" as const, source: {kind: "namedRange" as const, name: "FutureChoices"}},
  ]) expect((await runtime.execute({kind: "dataValidation.create", sheetId: "sheet-1", definition: {...definition(), condition}})).status).toBe("committed");
  const before = runtime.snapshot();
  for (const input of [
    {...definition(), ranges: []},
    {...definition(), ranges: [{start: {row: 1048576, col: 0}, end: {row: 1048576, col: 1}}]},
    {...definition(), condition: {kind: "list" as const, source: {kind: "reference" as const, formula: "=SUM(A1)"}, formulaAnchor: {row: 0, col: 0}}},
  ]) expect((await runtime.execute({kind: "dataValidation.create", sheetId: "sheet-1", definition: input})).status).toBe("rejected");
  expect((await runtime.execute({kind: "dataValidation.remove", sheetId: "sheet-1", ruleIds: ["missing"]})).status).toBe("rejected");
  expect(runtime.snapshot()).toBe(before);
});

it("applies shared command budgets without publishing partial rule metadata", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10, calculationLimits: {maxMaterializedCells: 1}}, () => {});
  const before = runtime.snapshot(); let publications = 0; runtime.subscribe(() => publications++);
  expect(await runtime.execute({kind: "dataValidation.create", sheetId: "sheet-1", definition: definition()})).toMatchObject({status: "rejected", code: "calculationLimit"});
  expect(runtime.snapshot()).toBe(before); expect(publications).toBe(0);
});
