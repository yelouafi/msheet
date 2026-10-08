import {expect, it} from "vitest";
import {createWorkbookRuntime} from "../index";

it("preserves the original alternating whole-number and decimal comparison fixtures", async () => {
  const cases = [
    {operator: "equal", operand: 5, valid: 5, invalid: 4},
    {operator: "notEqual", operand: 5, valid: 4, invalid: 5},
    {operator: "greaterThan", operand: 5, valid: 6, invalid: 5},
    {operator: "lessThan", operand: 5, valid: 4, invalid: 5},
    {operator: "greaterThanOrEqual", operand: 5, valid: 5, invalid: 4},
    {operator: "lessThanOrEqual", operand: 5, valid: 5, invalid: 6},
    {operator: "between", operand: 2, operand2: 5, valid: 4, invalid: 6},
    {operator: "notBetween", operand: 2, operand2: 5, valid: 6, invalid: 4},
  ] as const;
  for (const [row, comparison] of cases.entries()) {
    const runtime = createWorkbookRuntime({rows: 20, cols: 8}, () => {});
    try {
      const point = {row, col: 0}, sheetId = "sheet-1";
      const mode = row % 2 === 0 ? "wholeNumber" : "decimal";
      expect((await runtime.execute({kind: "dataValidation.create", sheetId, definition: {
        ranges: [{start: point, end: point}], allowBlank: true, invalidBehavior: "reject",
        condition: {kind: "number", mode, operator: comparison.operator,
          operand: {kind: "literal", value: comparison.operand},
          ...("operand2" in comparison ? {operand2: {kind: "literal", value: comparison.operand2}} : {})},
      }})).status).toBe("committed");
      expect(runtime.snapshot().sheet(sheetId).dataValidationRules?.[0]?.id).toBe("rule-1");
      const write = (value: number) => runtime.execute({kind: "cells.write", sheetId, writes: [{...point, input: String(value)}]});
      const before = runtime.snapshot().document();
      const accepted = await write(comparison.valid);
      expect(accepted.status).toBe("committed");
      expect(accepted.validation?.length ?? 0).toBe(0);
      const after = runtime.snapshot();
      expect(await write(comparison.invalid)).toMatchObject({status: "rejected", code: "dataValidation",
        validation: [{ruleId: "rule-1", behavior: "reject", constraint: mode}]});
      expect(runtime.snapshot()).toBe(after);
      if (accepted.status !== "committed") throw new Error("Expected accepted comparison input");
      expect((await runtime.restore(accepted.commit.history, "undo")).status).toBe("committed");
      expect(runtime.snapshot().document()).toEqual(before);
      expect((await runtime.restore(accepted.commit.history, "redo")).status).toBe("committed");
      expect(runtime.snapshot().document()).toEqual(after.document());
    } finally {runtime.dispose();}
  }
});
