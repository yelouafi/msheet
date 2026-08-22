import { describe, expect, it } from "vitest";
import {
  SpreadsheetEngine,
  type WorkbookRangeFillMetadataPlan,
} from "../index";

function emptyMetadataPlan(): WorkbookRangeFillMetadataPlan {
  return {
    borderPatches: [],
    conditionalFormats: [],
    dataValidationRules: [],
    targetCoords: [],
    targetRanges: [],
  };
}

describe("prospective range-list data validation", () => {
  it("validates the full writeRangeFill batch and returns only the genuine warning", () => {
    const engine = new SpreadsheetEngine({ cols: 6, persistence: null, rows: 6 });
    const sheetId = engine.getState().sheetOrder[0]!;
    expect(engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 1, col: 0 } }],
      source: {
        kind: "range",
        sheetId,
        range: { start: { row: 0, col: 1 }, end: { row: 1, col: 1 } },
      },
      invalidBehavior: "warn",
    })).toBe("dv-1");

    expect(engine.writeRangeFill(sheetId, [
      { kind: "input", sheetId, row: 0, col: 0, input: "Allowed" },
      { kind: "input", sheetId, row: 1, col: 0, input: "Invalid" },
      { kind: "input", sheetId, row: 0, col: 1, input: "Allowed" },
      { kind: "input", sheetId, row: 1, col: 1, input: "Other" },
    ], emptyMetadataPlan())).toEqual({
      ok: true,
      changed: true,
      changedCount: 4,
      warnings: [{
        code: "dataValidationWarning",
        message: "This value is not in the allowed list: Allowed, Other",
        sheetId,
        coord: { row: 1, col: 0 },
        ruleId: "dv-1",
        behavior: "warn",
        conditionKind: "list",
      }],
    });
  });

  it("still rejects a genuinely invalid final value atomically", () => {
    const engine = new SpreadsheetEngine({ cols: 6, persistence: null, rows: 6 });
    const sheetId = engine.getState().sheetOrder[0]!;
    expect(engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      source: {
        kind: "range",
        sheetId,
        range: { start: { row: 0, col: 1 }, end: { row: 1, col: 1 } },
      },
      invalidBehavior: "reject",
    })).toBe("dv-1");
    const before = engine.createDocumentSnapshot();

    expect(engine.writeRangeFill(sheetId, [
      { kind: "input", sheetId, row: 0, col: 0, input: "Invalid" },
      { kind: "input", sheetId, row: 0, col: 1, input: "Allowed" },
      { kind: "input", sheetId, row: 1, col: 1, input: "Other" },
    ], emptyMetadataPlan())).toEqual({
      ok: false,
      changed: false,
      changedCount: 0,
      error: {
        code: "dataValidation",
        message: "Choose one of: Allowed, Other",
        sheetId,
        coord: { row: 0, col: 0 },
        ruleId: "dv-1",
        behavior: "reject",
        conditionKind: "list",
      },
    });
    expect(engine.createDocumentSnapshot()).toEqual(before);
  });
});
