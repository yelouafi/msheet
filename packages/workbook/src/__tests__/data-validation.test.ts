import { describe, expect, it } from "vitest";
import {
  SpreadsheetEngine,
  parseNativeWorkbook,
  serializeNativeWorkbook,
} from "@msheet/workbook";

function createEngine(): SpreadsheetEngine {
  return new SpreadsheetEngine({ persistence: null, rows: 20, cols: 8 });
}

describe("data validation", () => {
  it("enforces a literal list through direct and batch writes", () => {
    const engine = createEngine();
    const sheetId = engine.getState().sheetOrder[0]!;
    const ruleId = engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 2, col: 0 } }],
      values: ["North", "South"],
    });

    expect(ruleId).toBe("dv-1");
    expect(engine.setCellInput(sheetId, 0, 0, "North")).toEqual({ ok: true });

    const rejected = engine.setCellInput(sheetId, 1, 0, "West");
    expect(rejected).toMatchObject({
      ok: false,
      error: {
        code: "dataValidation",
        coord: { row: 1, col: 0 },
        ruleId: "dv-1",
      },
    });
    expect(engine.getCellData(sheetId, 1, 0)).toBeUndefined();

    const batchRejected = engine.writeCells([
      { kind: "input", sheetId, row: 0, col: 0, input: "South" },
      { kind: "input", sheetId, row: 2, col: 0, input: "West" },
    ]);
    expect(batchRejected).toMatchObject({ ok: false, error: { code: "dataValidation" } });
    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe("North");
  });

  it("enforces allowBlank for delete, clear-input, and clearCells writes", () => {
    const engine = createEngine();
    const sheetId = engine.getState().sheetOrder[0]!;
    const ruleId = engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 2, col: 0 } }],
      values: ["North"],
      allowBlank: false,
    });

    engine.writeCells([
      { kind: "input", sheetId, row: 0, col: 0, input: "North" },
      { kind: "input", sheetId, row: 1, col: 0, input: "North" },
      { kind: "input", sheetId, row: 2, col: 0, input: "North" },
    ]);

    const deleteRejected = engine.writeCells([{
      kind: "delete",
      sheetId,
      row: 0,
      col: 0,
    }]);
    expect(deleteRejected).toMatchObject({
      ok: false,
      error: {
        code: "dataValidation",
        ruleId,
        behavior: "reject",
      },
    });
    if (deleteRejected.ok) throw new Error("Expected delete to be rejected");
    expect(deleteRejected.error.coord).toEqual({ row: 0, col: 0 });
    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe("North");

    const clearInputRejected = engine.writeCells([{
      kind: "clear-input",
      sheetId,
      row: 1,
      col: 0,
    }]);
    expect(clearInputRejected).toMatchObject({
      ok: false,
      error: { code: "dataValidation", coord: { row: 1, col: 0 } },
    });
    expect(engine.getCellData(sheetId, 1, 0)?.input).toBe("North");

    const clearRejected = engine.clearCells(sheetId, [{ row: 2, col: 0 }]);
    expect(clearRejected).toMatchObject({
      ok: false,
      error: { code: "dataValidation", coord: { row: 2, col: 0 } },
    });
    expect(engine.getCellData(sheetId, 2, 0)?.input).toBe("North");
  });

  it("supports blank, warning, and case-insensitive list semantics", () => {
    const engine = createEngine();
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 1 }, end: { row: 0, col: 1 } }],
      values: ["North"],
      allowBlank: false,
      invalidBehavior: "warn",
      errorMessage: { message: "Use North." },
    });

    expect(engine.getDataValidationResult(sheetId, { row: 0, col: 1 }, "north")).toMatchObject({
      valid: true,
    });
    expect(engine.getDataValidationResult(sheetId, { row: 0, col: 1 }, "")).toMatchObject({
      valid: false,
      behavior: "warn",
      message: { message: "Use North." },
    });
    expect(engine.setCellInput(sheetId, 0, 1, "")).toMatchObject({
      ok: true,
      warning: {
        code: "dataValidationWarning",
        message: "Use North.",
        coord: { row: 0, col: 1 },
      },
    });

    const batchWarning = engine.writeCells([{
      kind: "input",
      sheetId,
      row: 0,
      col: 1,
      input: "South",
    }]);
    expect(batchWarning).toMatchObject({
      ok: true,
      warnings: [{ code: "dataValidationWarning" }],
    });
    if (!batchWarning.ok) throw new Error("Expected warn-mode write to succeed");
    expect(batchWarning.warnings?.[0]?.coord).toEqual({ row: 0, col: 1 });
  });

  it("subtracts edited validation subranges instead of deleting the surrounding rule", () => {
    const engine = createEngine();
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 4, col: 0 } }],
      values: ["Old"],
    });

    engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 2, col: 0 }, end: { row: 2, col: 0 } }],
      values: ["New"],
    });

    expect(engine.getDataValidationRule(sheetId, { row: 0, col: 0 })?.condition).toEqual({
      kind: "list",
      values: ["Old"],
    });
    expect(engine.getDataValidationRule(sheetId, { row: 2, col: 0 })?.condition).toEqual({
      kind: "list",
      values: ["New"],
    });
    expect(engine.getDataValidationRule(sheetId, { row: 4, col: 0 })?.condition).toEqual({
      kind: "list",
      values: ["Old"],
    });

    expect(engine.clearDataValidationRules(sheetId, [
      { start: { row: 2, col: 0 }, end: { row: 2, col: 0 } },
    ])).toBe(true);
    expect(engine.getDataValidationRule(sheetId, { row: 2, col: 0 })).toBeNull();
    expect(engine.getDataValidationRule(sheetId, { row: 0, col: 0 })?.condition.values).toEqual(["Old"]);
    expect(engine.getDataValidationRule(sheetId, { row: 4, col: 0 })?.condition.values).toEqual(["Old"]);
  });

  it("commits a partial clear of a single rule", () => {
    const engine = createEngine();
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 4, col: 0 } }],
      values: ["Allowed"],
    });

    expect(engine.clearDataValidationRules(sheetId, [
      { start: { row: 2, col: 0 }, end: { row: 2, col: 0 } },
    ])).toBe(true);
    expect(engine.getDataValidationRule(sheetId, { row: 2, col: 0 })).toBeNull();
    expect(engine.getDataValidationRule(sheetId, { row: 0, col: 0 })).not.toBeNull();
    expect(engine.getDataValidationRule(sheetId, { row: 4, col: 0 })).not.toBeNull();
  });

  it("follows inserted rows and survives native round trips", () => {
    const engine = createEngine();
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 2, col: 0 }, end: { row: 4, col: 0 } }],
      values: ["Open", "Closed"],
    });

    expect(engine.insertRows(sheetId, 1, 1)).toBe(true);
    expect(engine.getDataValidationRules(sheetId)[0]?.ranges).toEqual([
      { start: { row: 3, col: 0 }, end: { row: 5, col: 0 } },
    ]);

    const restored = parseNativeWorkbook(serializeNativeWorkbook(engine.createPersistedState())).state;
    expect(restored.sheets[sheetId]?.dataValidationRules).toMatchObject([
      {
        id: "dv-1",
        condition: { kind: "list", values: ["Open", "Closed"] },
        ranges: [{ start: { row: 3, col: 0 }, end: { row: 5, col: 0 } }],
      },
    ]);
  });
});
