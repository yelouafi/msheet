import {expect, it} from "vitest";
import {createWorkbookRuntime, type DataValidationDefinition} from "../index";
const sheetId = "sheet-1", range = {start: {row: 0, col: 0}, end: {row: 1, col: 0}};
const definition: DataValidationDefinition = {ranges: [range], allowBlank: true, invalidBehavior: "reject",
  condition: {kind: "number", mode: "decimal", operator: "between", operand: {kind: "literal", value: 0}, operand2: {kind: "literal", value: 10}}};

it.each(["custom", "first", "second"] as const)("rejects malformed %s formulas across create apply update and composed commands", async field => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 8}, () => {});
  try {
    await runtime.execute({kind: "dataValidation.create", sheetId, definition});
    const invalid: DataValidationDefinition = {...definition, condition: field === "custom"
      ? {kind: "customFormula", formula: "=1+", formulaAnchor: range.start}
      : {kind: "number", mode: "decimal", operator: "between", operand: {kind: "literal", value: 0}, operand2: {kind: "literal", value: 10},
        [field === "first" ? "operand" : "operand2"]: {kind: "formula", formula: "=1+"}}};
    const before = runtime.snapshot(); let publications = 0;
    const unsubscribe = runtime.subscribe(() => publications++);
    for (const command of [
      {kind: "dataValidation.create" as const, sheetId, definition: invalid},
      {kind: "dataValidation.apply" as const, sheetId, definition: invalid},
      {kind: "dataValidation.update" as const, sheetId, ruleId: "rule-1", definition: invalid},
      {kind: "workbook.batch" as const, commands: [
        {kind: "cells.edit" as const, sheetId, row: 5, col: 5, input: "provisional"},
        {kind: "dataValidation.apply" as const, sheetId, definition: invalid},
      ]},
    ]) {
      expect((await runtime.execute(command)).status).toBe("rejected");
      expect(runtime.snapshot()).toBe(before);
    }
    expect(publications).toBe(0); unsubscribe();
    expect((await runtime.execute({kind: "dataValidation.create", sheetId, definition: {...definition, ranges: [{start: {row: 3, col: 0}, end: {row: 3, col: 0}}]}})).status).toBe("committed");
    expect(runtime.snapshot().sheet(sheetId).dataValidationRules!.map(rule => rule.id)).toEqual(["rule-1", "rule-2"]);
  } finally {runtime.dispose();}
});

it("charges formula syntax work before parsing and preserves the original rule on budget rejection", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 8, calculationLimits: {maxExpressionSteps: 1000, maxMaterializedCells: 1000}}, () => {});
  try {
    expect((await runtime.execute({kind: "dataValidation.create", sheetId, definition})).status).toBe("committed");
    const before = runtime.snapshot();
    expect(await runtime.execute({kind: "dataValidation.update", sheetId, ruleId: "rule-1", definition: {...definition,
      condition: {kind: "customFormula", formula: `=${"1+".repeat(600)}1`, formulaAnchor: range.start},
    }})).toMatchObject({status: "rejected", code: "calculationLimit"});
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});
