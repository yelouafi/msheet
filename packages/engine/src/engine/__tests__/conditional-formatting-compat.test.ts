import { describe, expect, it } from "vitest";
import { SpreadsheetEngine } from "../SpreadsheetEngine";
import { getEffectiveCellData } from "../conditional-formatting";

describe("engine conditional-formatting compatibility", () => {
  it("injects the standard service and default formula registry", () => {
    const engine = new SpreadsheetEngine({ persistence: null, rows: 5, cols: 5 });
    const sheetId = engine.getState().sheetOrder[0];
    if (!sheetId) throw new Error("Expected default sheet.");

    engine.setCellInput(sheetId, 0, 0, "2");
    engine.setCellInput(sheetId, 1, 0, "4");

    const ruleId = engine.addConditionalFormatRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 1, col: 0 } }],
      condition: { type: "formula", formula: "=SUM($A$1:$A$2)>5" },
      format: { bgColor: "#fce8e6" },
    });

    expect(ruleId).toBe("cf-1");
    const sheet = engine.getState().sheets[sheetId];
    expect(getEffectiveCellData(sheet, { row: 0, col: 0 })?.format?.bgColor).toBe("#fce8e6");
  });
});
