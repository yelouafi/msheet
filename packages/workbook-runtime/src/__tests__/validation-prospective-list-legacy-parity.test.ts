import {expect, it} from "vitest";
import {createWorkbookRuntime} from "../index";

it.each(["warn", "reject"] as const)("preserves original prospective range-list %s feedback and atomic content", async behavior => {
  const runtime = createWorkbookRuntime({rows: 6, cols: 6}, () => {}), sheetId = "sheet-1";
  try {
    expect((await runtime.execute({kind: "dataValidation.create", sheetId, definition: {
      ranges: [{start: {row: 0, col: 0}, end: {row: behavior === "warn" ? 1 : 0, col: 0}}], allowBlank: true, invalidBehavior: behavior,
      condition: {kind: "list", source: {kind: "range", sheetId, range: {start: {row: 0, col: 1}, end: {row: 1, col: 1}}}},
    }})).status).toBe("committed");
    expect(runtime.snapshot().sheet(sheetId).dataValidationRules?.[0]?.id).toBe("rule-1");
    const before = runtime.snapshot();
    const writes = behavior === "warn" ? [
      {row: 0, col: 0, input: "Allowed"}, {row: 1, col: 0, input: "Invalid"},
      {row: 0, col: 1, input: "Allowed"}, {row: 1, col: 1, input: "Other"},
    ] : [{row: 0, col: 0, input: "Invalid"}, {row: 0, col: 1, input: "Allowed"}, {row: 1, col: 1, input: "Other"}];
    const result = await runtime.execute({kind: "cells.write", sheetId, writes});
    expect(result.status).toBe(behavior === "warn" ? "committed" : "rejected");
    expect(result.validation).toEqual([{sheetId, row: behavior === "warn" ? 1 : 0, col: 0,
      ruleId: "rule-1", behavior, constraint: "list", allowedValues: ["Allowed", "Other"]}]);
    expect(Object.isFrozen(result.validation?.[0]?.allowedValues)).toBe(true);
    if (behavior === "reject") {
      expect(result).toMatchObject({code: "dataValidation"});
      expect(runtime.snapshot()).toBe(before);
      expect(runtime.snapshot().document()).toEqual(before.document());
    } else {
      expect(runtime.snapshot().document().sheets[sheetId].cells).toHaveLength(4);
      for (const write of writes) expect(runtime.snapshot().cell(sheetId, write)?.input).toBe(write.input);
      if (result.status !== "committed") throw new Error("Expected warned commit");
      const after = runtime.snapshot().document();
      await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
      await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
    }
  } finally {runtime.dispose();}
});
