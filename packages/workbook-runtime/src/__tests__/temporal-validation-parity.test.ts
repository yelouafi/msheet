import {expect, it} from "vitest";
import {FULL_PRESET_FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {buildDateSerial} from "@msheet/core/temporal";
import {createWorkbookRuntime, loadWorkbookRuntime, type DataValidationDefinition} from "../index";

const sheetId = "sheet-1", point = {row: 0, col: 0};
const definition = (mode: "date" | "time", value: number): DataValidationDefinition => ({
  ranges: [{start: point, end: point}], allowBlank: false, invalidBehavior: "reject",
  condition: {kind: "number", mode, operator: "equal", operand: {kind: "literal", value}},
});

it("validates locale-aware dates and calculated times against literal and formula bounds after reload", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10, formulaFunctionPacks: FULL_PRESET_FORMULA_FUNCTION_PACKS}, () => {});
  expect((await runtime.execute({kind: "workbook.setSettings", settings: {locale: "en-GB", dateOrderPreference: "dmy"}})).status).toBe("committed");
  const dateRule = {...definition("date", buildDateSerial(2026, 8, 1)), condition: {
    kind: "number" as const, mode: "date" as const, operator: "between" as const,
    operand: {kind: "literal" as const, value: buildDateSerial(2026, 8, 1)},
    operand2: {kind: "formula" as const, formula: "=DATE(2026,8,31)"},
  }};
  expect((await runtime.execute({kind: "dataValidation.create", sheetId, definition: dateRule})).status).toBe("committed");
  const write = (input: string) => ({kind: "cells.write" as const, sheetId, writes: [{...point, input}]});
  for (const input of ["15/08/2026", "=DATE(2026,8,20)"]) expect((await runtime.execute(write(input))).status).toBe("committed");
  for (const input of ["01/09/2026", "12:00:00", "not a date"]) expect((await runtime.execute(write(input))).status).toBe("rejected");
  const document = JSON.parse(JSON.stringify(runtime.snapshot().document()));
  expect(document.sheets[sheetId].dataValidationRules[0].condition).toEqual(dateRule.condition);
  const loaded = loadWorkbookRuntime(document, {formulaFunctionPacks: FULL_PRESET_FORMULA_FUNCTION_PACKS}, () => {});
  if (loaded.status !== "loaded") throw new Error("Expected date rule reload");
  expect((await loaded.runtime.execute(write("01/09/2026"))).status).toBe("rejected");
  expect((await loaded.runtime.execute(write("31/08/2026"))).status).toBe("committed");
  loaded.runtime.dispose();
  const timeRule = {...definition("time", 9 / 24), condition: {
    kind: "number" as const, mode: "time" as const, operator: "between" as const,
    operand: {kind: "literal" as const, value: 9 / 24}, operand2: {kind: "formula" as const, formula: "=TIME(17,0,0)"},
  }};
  expect((await runtime.execute({kind: "dataValidation.update", sheetId, ruleId: "rule-1", definition: timeRule})).status).toBe("committed");
  for (const input of ["12:30:00", "=TIME(12,30,0)"]) expect((await runtime.execute(write(input))).status).toBe("committed");
  for (const input of ["18:00:00", "08/09/2026"]) expect((await runtime.execute(write(input))).status).toBe("rejected");
  expect((await runtime.execute({kind: "dataValidation.update", sheetId, ruleId: "rule-1", definition: {
    ...definition("time", 0.5), invalidBehavior: "warn", condition: {kind: "number", mode: "time", operator: "equal",
      operand: {kind: "formula", formula: "=TIME(12,34,56)"}},
  }})).status).toBe("committed");
  const exact = await runtime.execute(write("=TIME(12,34,56)"));
  expect(exact.status).toBe("committed");
  expect(exact.validation?.length ?? 0).toBe(0);
  expect(await runtime.execute(write("12:34:55"))).toMatchObject({status: "committed", validation: [{behavior: "warn"}]});
  runtime.dispose();
});

it("rejects temporal literal bounds that cannot survive the rule editor across commands and loading", async () => {
  for (const [mode, invalidValues] of [
    ["date", [-1, 0.5, 2_958_466]],
    ["time", [-0.5, 1, 0.123456789, 0.9999999999995]],
  ] as const) {
    const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
    expect((await runtime.execute({kind: "dataValidation.create", sheetId, definition: definition(mode, 0)})).status).toBe("committed");
    const before = runtime.snapshot();
    let publications = 0;
    const unsubscribe = runtime.subscribe(() => publications++);
    for (const value of invalidValues) for (const field of ["operand", "operand2"] as const) {
      const invalid: DataValidationDefinition = field === "operand" ? definition(mode, value) : {
        ...definition(mode, 0), condition: {kind: "number", mode, operator: "between",
          operand: {kind: "literal", value: 0}, operand2: {kind: "literal", value}},
      };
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
      const document = JSON.parse(JSON.stringify(before.document()));
      document.sheets[sheetId].dataValidationRules[0].condition = invalid.condition;
      expect(loadWorkbookRuntime(document, {}, () => {}).status).toBe("rejected");
    }
    expect(publications).toBe(0);
    unsubscribe();
    runtime.dispose();
  }
});

it("retains date endpoints and whole-second time bounds through reload and exact history", async () => {
  for (const [mode, values] of [["date", [0, 2_958_465]], ["time", [0, 0.5, 45_296 / 86_400, 86_399 / 86_400]]] as const) {
    for (const value of values) {
      const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
      const before = runtime.snapshot().document();
      const created = await runtime.execute({kind: "dataValidation.create", sheetId, definition: definition(mode, value)});
      if (created.status !== "committed") throw new Error("Expected temporal rule creation");
      const after = runtime.snapshot().document();
      expect(after.sheets[sheetId].dataValidationRules?.[0].condition).toEqual(definition(mode, value).condition);
      const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {}, () => {});
      if (loaded.status !== "loaded") throw new Error("Expected temporal rule loading");
      expect(loaded.runtime.snapshot().document()).toEqual(after);
      expect((await runtime.restore(created.commit.history, "undo")).status).toBe("committed");
      expect(runtime.snapshot().document()).toEqual(before);
      expect((await runtime.restore(created.commit.history, "redo")).status).toBe("committed");
      expect(runtime.snapshot().document()).toEqual(after);
      loaded.runtime.dispose();
      runtime.dispose();
    }
  }
});
