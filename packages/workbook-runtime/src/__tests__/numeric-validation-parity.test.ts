import { expect, it } from "vitest";
import { createWorkbookRuntime, loadWorkbookRuntime, type DataValidationDefinition } from "../index";

const sheetId = "sheet-1";
const point = {row: 0, col: 0};
const create = () => createWorkbookRuntime({rows: 10, cols: 10}, () => {});
const write = (input: string) => ({kind: "cells.write" as const, sheetId, writes: [{...point, input}]});
const definition = (condition: DataValidationDefinition["condition"]): DataValidationDefinition => ({
  ranges: [{start: point, end: point}], allowBlank: false, invalidBehavior: "reject", condition,
});
const cases = [
  {operator: "equal", operand: 3, valid: 3, invalid: 4},
  {operator: "notEqual", operand: 3, valid: 4, invalid: 3},
  {operator: "greaterThan", operand: 3, valid: 4, invalid: 3},
  {operator: "lessThan", operand: 3, valid: 2, invalid: 3},
  {operator: "greaterThanOrEqual", operand: 3, valid: 3, invalid: 2},
  {operator: "lessThanOrEqual", operand: 3, valid: 3, invalid: 4},
  {operator: "between", operand: 2, operand2: 4, valid: 3, invalid: 1},
  {operator: "notBetween", operand: 2, operand2: 4, valid: 1, invalid: 3},
] as const;

it("enforces every comparison for whole numbers, decimals and text lengths through public writes", async () => {
  for (const mode of ["wholeNumber", "decimal", "textLength"] as const) for (const comparison of cases) {
    const runtime = create();
    expect((await runtime.execute({kind: "dataValidation.create", sheetId, definition: definition({
      kind: "number", mode, operator: comparison.operator, operand: {kind: "literal", value: comparison.operand},
      ...("operand2" in comparison ? {operand2: {kind: "literal" as const, value: comparison.operand2}} : {}),
    })})).status).toBe("committed");
    const input = (value: number) => mode === "textLength" ? "x".repeat(value) : String(value);
    const before = runtime.snapshot().document();
    const accepted = await runtime.execute(write(input(comparison.valid)));
    expect(accepted.status).toBe("committed");
    const after = runtime.snapshot();
    let publications = 0;
    const unsubscribe = runtime.subscribe(() => publications++);
    expect(await runtime.execute(write(input(comparison.invalid)))).toMatchObject({status: "rejected", code: "dataValidation"});
    expect(runtime.snapshot()).toBe(after);
    expect(publications).toBe(0);
    unsubscribe();
    if (accepted.status !== "committed") throw new Error("Expected accepted write");
    expect((await runtime.restore(accepted.commit.history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(before);
    expect((await runtime.restore(accepted.commit.history, "redo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(after.document());
    runtime.dispose();
  }
});

it("validates calculated text against formula bounds and preserves Unicode, precision and whitespace semantics", async () => {
  const runtime = create();
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input: "2"}, {row: 0, col: 2, input: "4"}]});
  const bounds = definition({kind: "number", mode: "textLength", operator: "between",
    operand: {kind: "formula", formula: "=B1"}, operand2: {kind: "formula", formula: "=C1"}, formulaAnchor: point});
  expect((await runtime.execute({kind: "dataValidation.create", sheetId, definition: bounds})).status).toBe("committed");
  for (const input of ['="abc"', '="abcd"']) expect((await runtime.execute(write(input))).status).toBe("committed");
  for (const input of ['="a"', '="abcde"']) expect((await runtime.execute(write(input))).status).toBe("rejected");
  const document = JSON.parse(JSON.stringify(runtime.snapshot().document()));
  expect(document.sheets[sheetId].dataValidationRules[0].condition).toEqual(bounds.condition);
  const loaded = loadWorkbookRuntime(document, {}, () => {});
  if (loaded.status !== "loaded") throw new Error("Expected loaded document");
  expect((await loaded.runtime.execute(write('="a"'))).status).toBe("rejected");
  expect((await loaded.runtime.execute(write('="ab"'))).status).toBe("committed");
  loaded.runtime.dispose();
  for (const [length, inputs] of [[1, ["😀"]], [3, ["=0.1+0.2", " a ", "   "]]] as const) {
    expect((await runtime.execute({kind: "dataValidation.update", sheetId, ruleId: "rule-1", definition: definition({
      kind: "number", mode: "textLength", operator: "equal", operand: {kind: "literal", value: length},
    })})).status).toBe("committed");
    for (const input of inputs) {
      expect((await runtime.execute(write(input))).status).toBe("committed");
      if (!input.startsWith("=")) expect(runtime.snapshot().cell(sheetId, point)).toMatchObject({input, value: input, source: {kind: "text"}});
    }
  }
  for (const value of [-1, 1.5]) {
    const before = runtime.snapshot();
    expect((await runtime.execute({kind: "dataValidation.create", sheetId, definition: definition({
      kind: "number", mode: "textLength", operator: "equal", operand: {kind: "literal", value},
    })})).status).toBe("rejected");
    expect(runtime.snapshot()).toBe(before);
  }
  runtime.dispose();
});

it("preserves allow, warn and reject text-length feedback across document reload", async () => {
  for (const invalidBehavior of ["allow", "warn", "reject"] as const) {
    const runtime = create();
    expect((await runtime.execute({kind: "dataValidation.create", sheetId, definition: {
      ...definition({kind: "number", mode: "textLength", operator: "equal", operand: {kind: "literal", value: 2}}), invalidBehavior,
    }})).status).toBe("committed");
    const document = JSON.parse(JSON.stringify(runtime.snapshot().document()));
    expect(document.sheets[sheetId].dataValidationRules[0]).toMatchObject({invalidBehavior,
      condition: {kind: "number", mode: "textLength", operator: "equal", operand: {kind: "literal", value: 2}}});
    const loaded = loadWorkbookRuntime(document, {}, () => {});
    if (loaded.status !== "loaded") throw new Error("Expected loaded document");
    for (const target of [runtime, loaded.runtime]) {
      const before = target.snapshot();
      const result = await target.execute(write("bad"));
      expect(result.status).toBe(invalidBehavior === "reject" ? "rejected" : "committed");
      expect(result.validation).toMatchObject([{ruleId: "rule-1", behavior: invalidBehavior}]);
      if (invalidBehavior === "reject") expect(target.snapshot()).toBe(before);
      else expect(target.snapshot().cell(sheetId, point)?.input).toBe("bad");
      target.dispose();
    }
  }
});

it("rejects invalid text-length bounds atomically in creates, updates, batches and document loading", async () => {
  const runtime = create();
  const valid = definition({kind: "number", mode: "textLength", operator: "between",
    operand: {kind: "literal", value: 0}, operand2: {kind: "literal", value: 3}});
  expect((await runtime.execute({kind: "dataValidation.create", sheetId, definition: valid})).status).toBe("committed");
  expect((await runtime.execute(write('=""'))).status).toBe("committed");
  for (const field of ["operand", "operand2"] as const) for (const value of [-1, 1.5, Number.MAX_SAFE_INTEGER + 1]) {
    const invalid = {...valid, condition: {...valid.condition, [field]: {kind: "literal" as const, value}}};
    const before = runtime.snapshot();
    let publications = 0;
    const unsubscribe = runtime.subscribe(() => publications++);
    for (const command of [
      {kind: "dataValidation.create" as const, sheetId, definition: invalid},
      {kind: "dataValidation.update" as const, sheetId, ruleId: "rule-1", definition: invalid},
      {kind: "workbook.batch" as const, commands: [
        {kind: "sheet.create" as const, name: "Temporary"},
        {kind: "dataValidation.create" as const, sheetId, definition: invalid},
      ]},
    ]) {
      expect((await runtime.execute(command)).status).toBe("rejected");
      expect(runtime.snapshot()).toBe(before);
    }
    expect(publications).toBe(0);
    unsubscribe();
    const document = JSON.parse(JSON.stringify(before.document()));
    document.sheets[sheetId].dataValidationRules[0].condition[field].value = value;
    expect(loadWorkbookRuntime(document, {}, () => {}).status).toBe("rejected");
  }
  runtime.dispose();
});
