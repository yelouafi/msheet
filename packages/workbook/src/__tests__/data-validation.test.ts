import { describe, expect, it, vi } from "vitest";
import {
  cloneDataValidationRule,
  SpreadsheetEngine,
  normalizeDataValidationRule,
  rewriteDataValidationConditionFormulas,
} from "@msheet/workbook";
import type {
  ConditionalFormatCondition,
  DataValidationRule,
} from "@msheet/core/types";
import { WorkbookKernel } from "../WorkbookKernel";
import { rewriteConditionalFormatConditionFormulas } from "../conditional-format-formulas";
import { buildDateSerial, buildTimeSerial } from "@msheet/core/temporal";
import { roundTripWorkbookDocument } from "./helpers/workbook-document";

function createEngine(): SpreadsheetEngine {
  return new SpreadsheetEngine({ persistence: null, rows: 20, cols: 8 });
}

function getListCondition(rule: ReturnType<SpreadsheetEngine["getDataValidationRule"]> | undefined) {
  if (!rule || rule.condition.kind !== "list") throw new Error("Expected a list validation rule");
  return rule.condition;
}

describe("data validation", () => {
  it("clones and rewrites formula-bearing condition variants through exhaustive registries", () => {
    const numericRule: DataValidationRule = {
      id: "numeric",
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 1, col: 1 } }],
      condition: {
        kind: "number",
        mode: "decimal",
        operator: "between",
        operand: { kind: "formula", formula: "=A1" },
        operand2: { kind: "formula", formula: "=B1" },
        formulaAnchor: { row: 0, col: 0 },
      },
      invalidBehavior: "reject",
      allowBlank: false,
    };
    const clone = cloneDataValidationRule(numericRule);
    expect(clone).toEqual(numericRule);
    expect(clone.condition).not.toBe(numericRule.condition);
    if (clone.condition.kind !== "number" || numericRule.condition.kind !== "number") {
      throw new Error("Expected numeric validation conditions.");
    }
    expect(clone.condition.operand).not.toBe(numericRule.condition.operand);
    expect(clone.condition.formulaAnchor).not.toBe(numericRule.condition.formulaAnchor);

    expect(rewriteDataValidationConditionFormulas(
      numericRule.condition,
      (formula) => `${formula}+1`,
    )).toMatchObject({
      operand: { formula: "=A1+1" },
      operand2: { formula: "=B1+1" },
    });
    expect(rewriteDataValidationConditionFormulas({
      kind: "customFormula",
      formula: "=C1>0",
      formulaAnchor: { row: 0, col: 0 },
    }, (formula) => `${formula}+1`)).toMatchObject({ formula: "=C1>0+1" });
  });

  it("rewrites every formula-bearing conditional-format variant", () => {
    const conditions: ConditionalFormatCondition[] = [
      {
        type: "cellValue",
        operator: "between",
        value: { kind: "formula", formula: "=A1" },
        value2: { kind: "formula", formula: "=B1" },
      },
      { type: "text", operator: "contains", value: { kind: "formula", formula: "=C1" } },
      {
        type: "colorScale",
        minColor: "#000000",
        min: { type: "formula", value: { kind: "formula", formula: "=D1" } },
        maxColor: "#ffffff",
        max: { type: "formula", value: { kind: "formula", formula: "=E1" } },
      },
      {
        type: "dataBar",
        color: "#336699",
        min: { type: "formula", value: { kind: "formula", formula: "=F1" } },
        max: { type: "formula", value: { kind: "formula", formula: "=G1" } },
      },
      {
        type: "iconSet",
        iconSet: "3Arrows",
        thresholds: [
          { type: "percent", value: { kind: "formula", formula: "=H1" } },
          { type: "formula", value: { kind: "formula", formula: "=I1" } },
        ],
      },
      { type: "formula", formula: "=J1>0" },
      { type: "date", operator: "dateAfter", value: { kind: "formula", formula: "=K1" } },
    ];
    const rewritten = conditions.map((condition) => (
      rewriteConditionalFormatConditionFormulas(
        condition,
        (formula) => formula.replace(/1/g, "2"),
      )
    ));
    expect(JSON.stringify(rewritten)).not.toContain("1");
    expect(JSON.stringify(rewritten)).toContain("=K2");
  });

  it("bulk-replaces validation through one update and persistence cycle", () => {
    const save = vi.fn();
    const engine = new SpreadsheetEngine({
      persistence: { load: () => null, save },
      rows: 20,
      cols: 8,
    });
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 2, col: 0 } }],
      source: { kind: "literal", values: ["old"] },
    });
    save.mockClear();
    const notify = vi.fn();
    const unsubscribe = engine.subscribe(notify);

    expect(engine.replaceDataValidationRules(
      sheetId,
      [{ start: { row: 1, col: 0 }, end: { row: 2, col: 0 } }],
      [
        {
          id: "captured-list",
          ranges: [{ start: { row: 1, col: 0 }, end: { row: 1, col: 0 } }],
          condition: {
            kind: "list",
            source: { kind: "literal", values: ["new"] },
          },
          invalidBehavior: "reject",
          allowBlank: true,
        },
        {
          id: "captured-boolean",
          ranges: [{ start: { row: 2, col: 0 }, end: { row: 2, col: 0 } }],
          condition: { kind: "boolean" },
          presentation: { kind: "checkbox" },
          invalidBehavior: "reject",
          allowBlank: true,
        },
      ],
    )).toBe(true);
    unsubscribe();

    expect(notify).toHaveBeenCalledTimes(1);
    expect(save).toHaveBeenCalledTimes(1);
    expect(engine.getDataValidationRule(sheetId, { row: 0, col: 0 })?.condition)
      .toMatchObject({ kind: "list", source: { kind: "literal", values: ["old"] } });
    expect(engine.getDataValidationRule(sheetId, { row: 1, col: 0 })?.condition)
      .toMatchObject({ kind: "list", source: { kind: "literal", values: ["new"] } });
    expect(engine.getDataValidationRule(sheetId, { row: 2, col: 0 })?.condition)
      .toEqual({ kind: "boolean" });
    expect(new Set(engine.getDataValidationRules(sheetId).map((rule) => rule.id)).size).toBe(3);
  });

  it("migrates legacy numeric operands into durable literal operands", () => {
    expect(normalizeDataValidationRule({
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      condition: {
        kind: "number",
        mode: "decimal",
        operator: "between",
        operand: 1,
        operand2: 2,
      },
    })).toMatchObject({
      condition: {
        operand: { kind: "literal", value: 1 },
        operand2: { kind: "literal", value: 2 },
      },
    });
  });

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

  it("does not treat whitespace-only text as blank for non-length validation", () => {
    const engine = createEngine();
    const sheetId = engine.getState().sheetOrder[0]!;

    expect(engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      values: ["North"],
      allowBlank: true,
    })).toBe("dv-1");
    expect(engine.setCellInput(sheetId, 0, 0, "   ")).toMatchObject({
      ok: false,
      error: { code: "dataValidation" },
    });

    expect(engine.addBooleanDataValidationRule(sheetId, {
      ranges: [{ start: { row: 1, col: 0 }, end: { row: 1, col: 0 } }],
      presentation: { kind: "checkbox" },
      allowBlank: true,
    })).toBe("dv-2");
    expect(engine.setCellInput(sheetId, 1, 0, "   ")).toMatchObject({
      ok: false,
      error: { code: "dataValidation" },
    });

    const numericRules = [
      { mode: "wholeNumber" as const, operand: 1 },
      { mode: "decimal" as const, operand: 1 },
      { mode: "date" as const, operand: buildDateSerial(2026, 7, 8) },
      { mode: "time" as const, operand: buildTimeSerial(12, 0, 0) },
    ];
    for (const [index, rule] of numericRules.entries()) {
      const row = index + 2;
      expect(engine.addNumericDataValidationRule(sheetId, {
        ranges: [{ start: { row, col: 0 }, end: { row, col: 0 } }],
        mode: rule.mode,
        operator: "equal",
        operand: rule.operand,
        allowBlank: true,
      })).toBe(`dv-${index + 3}`);
      expect(engine.setCellInput(sheetId, row, 0, "   ")).toMatchObject({
        ok: false,
        error: { code: "dataValidation" },
      });
      expect(engine.getCellData(sheetId, row, 0)).toBeUndefined();
    }

    expect(engine.setCellInput(sheetId, 0, 0, "")).toEqual({ ok: true });
    expect(engine.getCellData(sheetId, 0, 0)).toBeUndefined();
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
    expect(getListCondition(engine.getDataValidationRule(sheetId, { row: 0, col: 0 })).values).toEqual(["Old"]);
    expect(getListCondition(engine.getDataValidationRule(sheetId, { row: 4, col: 0 })).values).toEqual(["Old"]);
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

    const restored = roundTripWorkbookDocument(engine.createPersistedState());
    expect(restored.sheets[sheetId]?.dataValidationRules).toMatchObject([
      {
        id: "dv-1",
        condition: { kind: "list", values: ["Open", "Closed"] },
        ranges: [{ start: { row: 3, col: 0 }, end: { row: 5, col: 0 } }],
      },
    ]);
  });

  it("resolves a range source live with formatted, ordered, blank-free unique values", () => {
    const engine = createEngine();
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.setCellInput(sheetId, 0, 3, "North");
    engine.setCellInput(sheetId, 1, 3, "north");
    engine.setCellInput(sheetId, 2, 3, "");
    engine.setCellInput(sheetId, 3, 3, "0.25");
    engine.setCellInput(sheetId, 0, 4, "FormulaOption");
    engine.setCellInput(sheetId, 4, 3, "=E1");
    engine.formatCells(sheetId, [{ row: 3, col: 3 }], { displayFormat: "0%" });

    const ruleId = engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      source: {
        kind: "range",
        sheetId,
        range: { start: { row: 0, col: 3 }, end: { row: 4, col: 3 } },
      },
    });
    expect(ruleId).toBe("dv-1");
    expect(engine.resolveDataValidationSource(
      getListCondition(engine.getDataValidationRule(sheetId, { row: 0, col: 0 })).source,
    )).toEqual({ values: ["North", "25%", "FormulaOption"] });

    engine.setCellInput(sheetId, 0, 3, "South");
    expect(engine.resolveDataValidationSource(
      getListCondition(engine.getDataValidationRule(sheetId, { row: 0, col: 0 })).source,
    )).toEqual({ values: ["South", "north", "25%", "FormulaOption"] });
    expect(engine.setCellInput(sheetId, 0, 0, "South")).toEqual({ ok: true });
    expect(engine.setCellInput(sheetId, 0, 0, "West")).toMatchObject({
      ok: false,
      error: { code: "dataValidation" },
    });
  });

  it("keeps empty and broken source rules durable with actionable errors", () => {
    const engine = createEngine();
    const sheetId = engine.getState().sheetOrder[0]!;
    expect(engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      source: {
        kind: "range",
        sheetId,
        range: { start: { row: 10, col: 3 }, end: { row: 12, col: 3 } },
      },
    })).toBe("dv-1");
    expect(engine.getDataValidationResult(sheetId, { row: 0, col: 0 }, "Anything")).toMatchObject({
      valid: false,
      sourceError: { code: "empty" },
    });
    expect(engine.getDataValidationRule(sheetId, { row: 0, col: 0 })).not.toBeNull();

    expect(engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 1, col: 0 }, end: { row: 1, col: 0 } }],
      source: { kind: "namedRange", name: "MissingOptions" },
    })).toBe("dv-2");
    expect(engine.getDataValidationResult(sheetId, { row: 1, col: 0 }, "Anything")).toMatchObject({
      valid: false,
      sourceError: { code: "missingNamedRange" },
    });
    expect(engine.createPersistedState().sheets[sheetId]?.dataValidationRules).toHaveLength(2);
  });

  it("tracks range sources structurally and named-range sources through resize and rename", () => {
    const engine = createEngine();
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.setCellInput(sheetId, 0, 3, "One");
    engine.setCellInput(sheetId, 1, 3, "Two");
    engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 5, col: 0 }, end: { row: 5, col: 0 } }],
      source: {
        kind: "range",
        sheetId,
        range: { start: { row: 0, col: 3 }, end: { row: 1, col: 3 } },
      },
    });
    expect(engine.insertRows(sheetId, 0, 1)).toBe(true);
    expect(getListCondition(engine.getDataValidationRule(sheetId, { row: 6, col: 0 })).source).toEqual({
      kind: "range",
      sheetId,
      range: { start: { row: 1, col: 3 }, end: { row: 2, col: 3 } },
    });

    expect(engine.defineNamedRange("Choices", {
      sheetId,
      start: { row: 1, col: 3 },
      end: { row: 2, col: 3 },
    })).toBe(true);
    engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 7, col: 0 }, end: { row: 7, col: 0 } }],
      source: { kind: "namedRange", name: "Choices" },
    });
    expect(engine.renameNamedRange("Choices", "RenamedChoices")).toBe(true);
    expect(getListCondition(engine.getDataValidationRule(sheetId, { row: 7, col: 0 })).source).toEqual({
      kind: "namedRange",
      name: "RenamedChoices",
    });
    expect(engine.defineNamedRange("RenamedChoices", {
      sheetId,
      start: { row: 1, col: 3 },
      end: { row: 3, col: 3 },
    })).toBe(true);
    expect(engine.resolveDataValidationSource(
      getListCondition(engine.getDataValidationRule(sheetId, { row: 7, col: 0 })).source,
    )).toEqual({ values: ["One", "Two"] });
    const restored = roundTripWorkbookDocument(engine.createPersistedState());
    expect(restored.sheets[sheetId]?.dataValidationRules).toMatchObject([
      { condition: { source: { kind: "range", sheetId } } },
      { condition: { source: { kind: "namedRange", name: "RenamedChoices" } } },
    ]);
  });

  it("tracks a range source on another sheet through structural edits", () => {
    const engine = createEngine();
    const targetSheetId = engine.getState().sheetOrder[0]!;
    const sourceSheetId = engine.addSheet();
    engine.setCellInput(sourceSheetId, 0, 0, "One");
    engine.setCellInput(sourceSheetId, 1, 0, "Two");
    engine.addListDataValidationRule(targetSheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      source: {
        kind: "range",
        sheetId: sourceSheetId,
        range: { start: { row: 0, col: 0 }, end: { row: 1, col: 0 } },
      },
    });

    expect(engine.insertRows(sourceSheetId, 0, 1)).toBe(true);
    const rule = engine.getDataValidationRule(targetSheetId, { row: 0, col: 0 });
    expect(getListCondition(rule).source).toEqual({
      kind: "range",
      sheetId: sourceSheetId,
      range: { start: { row: 1, col: 0 }, end: { row: 2, col: 0 } },
    });
    expect(engine.resolveDataValidationSource(getListCondition(rule).source)).toEqual({
      values: ["One", "Two"],
    });
  });

  it("keeps a completely deleted source broken instead of rebinding it", () => {
    const engine = createEngine();
    const targetSheetId = engine.getState().sheetOrder[0]!;
    const sourceSheetId = engine.addSheet();
    engine.setCellInput(sourceSheetId, 0, 0, "One");
    engine.setCellInput(sourceSheetId, 1, 0, "Two");
    engine.addListDataValidationRule(targetSheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      source: {
        kind: "range",
        sheetId: sourceSheetId,
        range: { start: { row: 0, col: 0 }, end: { row: 1, col: 0 } },
      },
    });

    expect(engine.deleteRows(sourceSheetId, 0, 2)).toBe(true);
    const rule = engine.getDataValidationRule(targetSheetId, { row: 0, col: 0 });
    expect(getListCondition(rule).source).toEqual({
      kind: "range",
      sheetId: sourceSheetId,
      range: { start: { row: 0, col: 0 }, end: { row: 1, col: 0 } },
      broken: { code: "deletedRange" },
    });
    expect(engine.resolveDataValidationSource(getListCondition(rule).source)).toMatchObject({
      values: [],
      error: { code: "deletedRange" },
    });
    expect(engine.setCellInput(targetSheetId, 0, 0, "One")).toMatchObject({
      ok: false,
      error: {
        code: "dataValidation",
        sourceError: { code: "deletedRange" },
      },
    });

    const restored = roundTripWorkbookDocument(engine.createPersistedState());
    expect(getListCondition(restored.sheets[targetSheetId]?.dataValidationRules?.[0])).toMatchObject({
      source: {
        kind: "range",
        sheetId: sourceSheetId,
        range: { start: { row: 0, col: 0 }, end: { row: 1, col: 0 } },
        broken: { code: "deletedRange" },
      },
    });
  });

  it("supports boolean checkbox rules with blank and invalid-content semantics", () => {
    const engine = createEngine();
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.setCellInput(sheetId, 0, 1, "maybe");
    engine.setCellInput(sheetId, 1, 1, "TRUE");
    engine.setCellInput(sheetId, 2, 1, "FALSE");

    const ruleId = engine.addBooleanDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 1 }, end: { row: 3, col: 1 } }],
      presentation: { kind: "checkbox" },
      allowBlank: true,
    });
    expect(ruleId).toBe("dv-1");
    expect(engine.getDataValidationRule(sheetId, { row: 1, col: 1 })).toMatchObject({
      condition: { kind: "boolean" },
      presentation: { kind: "checkbox" },
      allowBlank: true,
    });

    expect(engine.getDataValidationResult(sheetId, { row: 0, col: 1 }, "maybe"))
      .toMatchObject({ valid: false, behavior: "reject" });
    expect(engine.getDataValidationResult(sheetId, { row: 3, col: 1 }, ""))
      .toMatchObject({ valid: true });
    expect(engine.setCellInput(sheetId, 0, 1, "FALSE")).toEqual({ ok: true });
    expect(engine.getCellData(sheetId, 0, 1)?.input).toBe("FALSE");
    expect(engine.setCellInput(sheetId, 3, 1, "TRUE")).toEqual({ ok: true });
    expect(engine.clearCells(sheetId, [{ row: 3, col: 1 }])).toEqual({ ok: true });
    expect(engine.getCellData(sheetId, 3, 1)).toMatchObject({ input: "", value: null });

    const batchRejected = engine.writeCells([
      { kind: "input", sheetId, row: 1, col: 1, input: "TRUE" },
      { kind: "input", sheetId, row: 2, col: 1, input: "not-a-boolean" },
    ]);
    expect(batchRejected).toMatchObject({ ok: false, error: { code: "dataValidation" } });
    expect(engine.getCellData(sheetId, 1, 1)?.input).toBe("TRUE");

    expect(engine.insertRows(sheetId, 0, 1)).toBe(true);
    expect(engine.getDataValidationRule(sheetId, { row: 1, col: 1 })?.ranges).toEqual([
      { start: { row: 1, col: 1 }, end: { row: 4, col: 1 } },
    ]);
    const restored = roundTripWorkbookDocument(engine.createPersistedState());
    expect(restored.sheets[sheetId]?.dataValidationRules).toMatchObject([{
      id: ruleId,
      condition: { kind: "boolean" },
      presentation: { kind: "checkbox" },
      ranges: [{ start: { row: 1, col: 1 }, end: { row: 4, col: 1 } }],
    }]);
  });

  it("keeps checkbox clear and warning behavior atomic", () => {
    const engine = createEngine();
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.addBooleanDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 1, col: 0 } }],
      allowBlank: false,
      invalidBehavior: "warn",
      errorMessage: { message: "Use a checkbox value." },
    });
    engine.setCellInput(sheetId, 0, 0, "TRUE");
    expect(engine.clearCells(sheetId, [{ row: 0, col: 0 }])).toMatchObject({
      ok: true,
      warnings: [{ code: "dataValidationWarning", message: "Use a checkbox value." }],
    });
    expect(engine.getCellData(sheetId, 0, 0)).toMatchObject({ input: "", value: null });
  });

  it("shares all comparison operators across whole-number and decimal rules", () => {
    const cases = [
      { operator: "equal" as const, operand: 5, valid: 5, invalid: 4 },
      { operator: "notEqual" as const, operand: 5, valid: 4, invalid: 5 },
      { operator: "greaterThan" as const, operand: 5, valid: 6, invalid: 5 },
      { operator: "lessThan" as const, operand: 5, valid: 4, invalid: 5 },
      { operator: "greaterThanOrEqual" as const, operand: 5, valid: 5, invalid: 4 },
      { operator: "lessThanOrEqual" as const, operand: 5, valid: 5, invalid: 6 },
      { operator: "between" as const, operand: 2, operand2: 5, valid: 4, invalid: 6 },
      { operator: "notBetween" as const, operand: 2, operand2: 5, valid: 6, invalid: 4 },
    ];

    for (const [index, comparison] of cases.entries()) {
      const engine = createEngine();
      const sheetId = engine.getState().sheetOrder[0]!;
      expect(engine.addNumericDataValidationRule(sheetId, {
        ranges: [{ start: { row: index, col: 0 }, end: { row: index, col: 0 } }],
        mode: index % 2 === 0 ? "wholeNumber" : "decimal",
        ...comparison,
      })).toBe("dv-1");
      expect(engine.getDataValidationResult(sheetId, { row: index, col: 0 }, String(comparison.valid)))
        .toMatchObject({ valid: true });
      expect(engine.getDataValidationResult(sheetId, { row: index, col: 0 }, String(comparison.invalid)))
        .toMatchObject({ valid: false, behavior: "reject" });
    }
  });

  it("validates text length with every comparison operator and calculated values", () => {
    const cases = [
      { operator: "equal" as const, operand: 3, valid: "abc", invalid: "abcd" },
      { operator: "notEqual" as const, operand: 3, valid: "abcd", invalid: "abc" },
      { operator: "greaterThan" as const, operand: 3, valid: "abcd", invalid: "abc" },
      { operator: "lessThan" as const, operand: 3, valid: "ab", invalid: "abc" },
      { operator: "greaterThanOrEqual" as const, operand: 3, valid: "abc", invalid: "ab" },
      { operator: "lessThanOrEqual" as const, operand: 3, valid: "abc", invalid: "abcd" },
      { operator: "between" as const, operand: 2, operand2: 4, valid: "abc", invalid: "a" },
      { operator: "notBetween" as const, operand: 2, operand2: 4, valid: "a", invalid: "abc" },
    ];

    for (const [row, comparison] of cases.entries()) {
      const engine = createEngine();
      const sheetId = engine.getState().sheetOrder[0]!;
      expect(engine.addNumericDataValidationRule(sheetId, {
        ranges: [{ start: { row, col: 0 }, end: { row, col: 0 } }],
        mode: "textLength",
        ...comparison,
      })).toBe("dv-1");
      expect(engine.setCellInput(sheetId, row, 0, comparison.valid)).toEqual({ ok: true });
      expect(engine.setCellInput(sheetId, row, 0, comparison.invalid)).toMatchObject({
        ok: false,
        error: { code: "dataValidation", messageCode: "textLengthError" },
      });
    }

    const engine = createEngine();
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.setCellInput(sheetId, 0, 1, "2");
    engine.setCellInput(sheetId, 0, 2, "4");
    expect(engine.addNumericDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      mode: "textLength",
      operator: "between",
      operand: "=B1",
      operand2: "=C1",
      allowBlank: false,
    })).toBe("dv-1");
    expect(engine.setCellInput(sheetId, 0, 0, '=\"abc\"')).toEqual({ ok: true });
    expect(engine.setCellInput(sheetId, 0, 0, '=\"abcd\"')).toEqual({ ok: true });
    expect(engine.setCellInput(sheetId, 0, 0, '=\"a\"')).toMatchObject({
      ok: false,
      error: { code: "dataValidation", messageCode: "textLengthError" },
    });
    expect(engine.setCellInput(sheetId, 0, 0, '=\"abcde\"')).toMatchObject({
      ok: false,
      error: { code: "dataValidation", messageCode: "textLengthError" },
    });
    const restored = roundTripWorkbookDocument(engine.createPersistedState());
    expect(restored.sheets[sheetId]?.dataValidationRules?.[0]?.condition).toMatchObject({
      kind: "number",
      mode: "textLength",
      operator: "between",
      operand: { kind: "formula", formula: "=B1" },
      operand2: { kind: "formula", formula: "=C1" },
      formulaAnchor: { row: 0, col: 0 },
    });

    expect(engine.addNumericDataValidationRule(sheetId, {
      ranges: [{ start: { row: 1, col: 0 }, end: { row: 1, col: 0 } }],
      mode: "textLength",
      operator: "equal",
      operand: "1,5",
    })).toBeNull();
    expect(engine.addNumericDataValidationRule(sheetId, {
      ranges: [{ start: { row: 2, col: 0 }, end: { row: 2, col: 0 } }],
      mode: "textLength",
      operator: "equal",
      operand: "-1",
    })).toBeNull();

    const semanticsEngine = createEngine();
    const semanticsSheetId = semanticsEngine.getState().sheetOrder[0]!;
    semanticsEngine.addNumericDataValidationRule(semanticsSheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      mode: "textLength",
      operator: "equal",
      operand: 1,
    });
    expect(semanticsEngine.setCellInput(semanticsSheetId, 0, 0, "😀")).toEqual({ ok: true });

    semanticsEngine.addNumericDataValidationRule(semanticsSheetId, {
      ranges: [{ start: { row: 1, col: 0 }, end: { row: 1, col: 0 } }],
      mode: "textLength",
      operator: "equal",
      operand: 3,
    });
    expect(semanticsEngine.setCellInput(semanticsSheetId, 1, 0, "=0.1+0.2")).toEqual({ ok: true });

    semanticsEngine.addNumericDataValidationRule(semanticsSheetId, {
      ranges: [{ start: { row: 2, col: 0 }, end: { row: 3, col: 0 } }],
      mode: "textLength",
      operator: "equal",
      operand: 3,
      allowBlank: false,
    });
    expect(semanticsEngine.setCellInput(semanticsSheetId, 2, 0, " a ")).toEqual({ ok: true });
    expect(semanticsEngine.getCellData(semanticsSheetId, 2, 0)).toMatchObject({
      input: " a ",
      value: " a ",
      source: { kind: "text" },
    });
    expect(semanticsEngine.setCellInput(semanticsSheetId, 3, 0, "   ")).toEqual({ ok: true });
    expect(semanticsEngine.getCellData(semanticsSheetId, 3, 0)).toMatchObject({
      input: "   ",
      value: "   ",
      source: { kind: "text" },
    });
  });

  it("supports allow, warn, reject, native persistence, and formula bounds for text length", () => {
    const engine = createEngine();
    const sheetId = engine.getState().sheetOrder[0]!;
    for (const [row, invalidBehavior] of (["allow", "warn", "reject"] as const).entries()) {
      engine.addNumericDataValidationRule(sheetId, {
        ranges: [{ start: { row, col: 0 }, end: { row, col: 0 } }],
        mode: "textLength",
        operator: "equal",
        operand: 2,
        invalidBehavior,
      });
    }

    expect(engine.setCellInput(sheetId, 0, 0, "bad")).toEqual({ ok: true });
    expect(engine.setCellInput(sheetId, 1, 0, "bad")).toMatchObject({
      ok: true,
      warning: { code: "dataValidationWarning", messageCode: "textLengthWarning" },
    });
    expect(engine.setCellInput(sheetId, 2, 0, "bad")).toMatchObject({
      ok: false,
      error: { code: "dataValidation", messageCode: "textLengthError" },
    });

    const restored = roundTripWorkbookDocument(engine.createPersistedState());
    expect(restored.sheets[sheetId]?.dataValidationRules).toMatchObject([
      { condition: { kind: "number", mode: "textLength", operator: "equal", operand: { kind: "literal", value: 2 } } },
      { condition: { kind: "number", mode: "textLength", operator: "equal", operand: { kind: "literal", value: 2 } } },
      { condition: { kind: "number", mode: "textLength", operator: "equal", operand: { kind: "literal", value: 2 } } },
    ]);
  });

  it("uses ordinary locale-aware numeric parsing with explicit blank and invalid semantics", () => {
    const engine = new SpreadsheetEngine({
      persistence: null,
      rows: 20,
      cols: 8,
      locale: "de-DE",
      decimalSeparator: ",",
      thousandsSeparator: ".",
    });
    const sheetId = engine.getState().sheetOrder[0]!;
    expect(engine.addNumericDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 4, col: 0 } }],
      mode: "decimal",
      operator: "between",
      operand: "1.000,5",
      operand2: "2.000,5",
      allowBlank: false,
    })).toBe("dv-1");

    expect(engine.setCellInput(sheetId, 0, 0, "1.234,5")).toEqual({ ok: true });
    expect(engine.getCellData(sheetId, 0, 0)).toMatchObject({ input: "1234,5" });
    expect(engine.setCellInput(sheetId, 1, 0, "")).toMatchObject({
      ok: false,
      error: { code: "dataValidation", messageCode: "decimalError" },
    });
    expect(engine.setCellInput(sheetId, 2, 0, "not a number")).toMatchObject({
      ok: false,
      error: { code: "dataValidation" },
    });
    expect(engine.setCellInput(sheetId, 3, 0, "01/01/2026")).toMatchObject({
      ok: false,
      error: { code: "dataValidation" },
    });
    expect(engine.setCellInput(sheetId, 4, 0, "TRUE")).toMatchObject({
      ok: false,
      error: { code: "dataValidation" },
    });

    engine.addNumericDataValidationRule(sheetId, {
      ranges: [{ start: { row: 5, col: 0 }, end: { row: 5, col: 0 } }],
      mode: "wholeNumber",
      operator: "greaterThanOrEqual",
      operand: "1",
    });
    expect(engine.setCellInput(sheetId, 5, 0, "2")).toEqual({ ok: true });
    expect(engine.setCellInput(sheetId, 5, 0, "2,5")).toMatchObject({
      ok: false,
      error: { messageCode: "wholeNumberError" },
    });
  });

  it("validates locale-aware dates with literal and formula operands", () => {
    const engine = new SpreadsheetEngine({
      persistence: null,
      rows: 20,
      cols: 8,
      locale: "en-GB",
      dateOrderPreference: "dmy",
    });
    const sheetId = engine.getState().sheetOrder[0]!;
    expect(engine.addNumericDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 4, col: 0 } }],
      mode: "date",
      operator: "between",
      operand: "01/08/2026",
      operand2: "=DATE(2026,8,31)",
      allowBlank: false,
    })).toBe("dv-1");

    expect(engine.getDataValidationRule(sheetId, { row: 0, col: 0 })?.condition)
      .toMatchObject({
        kind: "number",
        mode: "date",
        operand: { kind: "literal", value: buildDateSerial(2026, 8, 1) },
        operand2: { kind: "formula", formula: "=DATE(2026,8,31)" },
      });
    expect(engine.setCellInput(sheetId, 0, 0, "15/08/2026")).toEqual({ ok: true });
    expect(engine.setCellInput(sheetId, 1, 0, "=DATE(2026,8,20)")).toEqual({ ok: true });
    expect(engine.setCellInput(sheetId, 2, 0, "01/09/2026")).toMatchObject({
      ok: false,
      error: { code: "dataValidation", messageCode: "dateError" },
    });
    expect(engine.setCellInput(sheetId, 3, 0, "12:00:00")).toMatchObject({
      ok: false,
      error: { messageCode: "dateError" },
    });
    expect(engine.setCellInput(sheetId, 4, 0, "not a date")).toMatchObject({
      ok: false,
      error: { messageCode: "dateError" },
    });

    expect(engine.addNumericDataValidationRule(sheetId, {
      ranges: [{ start: { row: 5, col: 0 }, end: { row: 5, col: 0 } }],
      mode: "date",
      operator: "equal",
      operand: "12:00:00",
    })).toBeNull();

    const restored = roundTripWorkbookDocument(engine.createPersistedState());
    expect(restored.sheets[sheetId]?.dataValidationRules?.[0]?.condition).toMatchObject({
      kind: "number",
      mode: "date",
      operand: { kind: "literal", value: buildDateSerial(2026, 8, 1) },
      operand2: { kind: "formula", formula: "=DATE(2026,8,31)" },
    });
  });

  it("validates times and compares formula results at spreadsheet precision", () => {
    const engine = createEngine();
    const sheetId = engine.getState().sheetOrder[0]!;
    expect(engine.addNumericDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 3, col: 0 } }],
      mode: "time",
      operator: "between",
      operand: "09:00:00",
      operand2: "=TIME(17,0,0)",
      allowBlank: false,
    })).toBe("dv-1");

    expect(engine.getDataValidationRule(sheetId, { row: 0, col: 0 })?.condition)
      .toMatchObject({
        kind: "number",
        mode: "time",
        operand: { kind: "literal", value: buildTimeSerial(9, 0, 0) },
        operand2: { kind: "formula", formula: "=TIME(17,0,0)" },
      });
    expect(engine.setCellInput(sheetId, 0, 0, "12:30:00")).toEqual({ ok: true });
    expect(engine.setCellInput(sheetId, 1, 0, "=TIME(12,30,0)")).toEqual({ ok: true });
    expect(engine.setCellInput(sheetId, 2, 0, "18:00:00")).toMatchObject({
      ok: false,
      error: { code: "dataValidation", messageCode: "timeError" },
    });
    expect(engine.setCellInput(sheetId, 3, 0, "08/09/2026")).toMatchObject({
      ok: false,
      error: { messageCode: "timeError" },
    });

    expect(engine.addNumericDataValidationRule(sheetId, {
      ranges: [{ start: { row: 4, col: 0 }, end: { row: 4, col: 0 } }],
      mode: "time",
      operator: "equal",
      operand: "=TIME(12,34,56)",
      invalidBehavior: "warn",
    })).toBe("dv-2");
    expect(engine.setCellInput(sheetId, 4, 0, "=TIME(12,34,56)")).toEqual({ ok: true });
    expect(engine.setCellInput(sheetId, 4, 0, "12:34:55")).toMatchObject({
      ok: true,
      warning: { code: "dataValidationWarning", messageCode: "timeWarning" },
    });

    expect(engine.addNumericDataValidationRule(sheetId, {
      ranges: [{ start: { row: 5, col: 0 }, end: { row: 5, col: 0 } }],
      mode: "time",
      operator: "equal",
      operand: "2026-08-09",
    })).toBeNull();
  });

  it("rejects literal temporal serials that cannot round-trip through the rule editor", () => {
    const engine = createEngine();
    const sheetId = engine.getState().sheetOrder[0]!;
    const range = [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }];

    expect(engine.addNumericDataValidationRule(sheetId, {
      ranges: range,
      mode: "date",
      operator: "equal",
      operand: 0.5,
    })).toBeNull();
    expect(engine.addNumericDataValidationRule(sheetId, {
      ranges: range,
      mode: "date",
      operator: "equal",
      operand: { kind: "literal", value: 0.5 },
    })).toBeNull();
    expect(normalizeDataValidationRule({
      ranges: range,
      condition: {
        kind: "number",
        mode: "date",
        operator: "equal",
        operand: 0.5,
      },
    })).toBeNull();

    expect(engine.addNumericDataValidationRule(sheetId, {
      ranges: range,
      mode: "time",
      operator: "equal",
      operand: 1,
    })).toBeNull();
    expect(engine.addNumericDataValidationRule(sheetId, {
      ranges: range,
      mode: "time",
      operator: "equal",
      operand: 0.123456789,
    })).toBeNull();
    expect(engine.addNumericDataValidationRule(sheetId, {
      ranges: range,
      mode: "time",
      operator: "equal",
      operand: 0.9999999999995,
    })).toBeNull();

    expect(engine.addNumericDataValidationRule(sheetId, {
      ranges: range,
      mode: "date",
      operator: "equal",
      operand: 0,
    })).toBe("dv-1");
    expect(engine.addNumericDataValidationRule(sheetId, {
      ranges: range,
      mode: "time",
      operator: "equal",
      operand: 0.5,
    })).toBe("dv-2");
  });

  it("validates formula-backed cells by calculated scalar result and round-trips numeric rules", () => {
    const engine = createEngine();
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.addNumericDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 4, col: 0 } }],
      mode: "decimal",
      operator: "greaterThan",
      operand: 1,
    });

    expect(engine.setCellInput(sheetId, 0, 0, "=1+1")).toEqual({ ok: true });
    expect(engine.getCellData(sheetId, 0, 0)).toMatchObject({
      input: "=1+1",
      value: { kind: "number", value: 2 },
    });
    expect(engine.setCellInput(sheetId, 1, 0, "=1/2")).toMatchObject({
      ok: false,
      error: { code: "dataValidation" },
    });
    expect(engine.setCellInput(sheetId, 2, 0, '=\"text\"')).toMatchObject({
      ok: false,
      error: { code: "dataValidation" },
    });
    expect(engine.setCellInput(sheetId, 3, 0, '=\"\"')).toEqual({ ok: true });
    expect(engine.setCellInput(sheetId, 4, 0, "=1/0")).toMatchObject({
      ok: false,
      error: { code: "dataValidation" },
    });
    engine.addNumericDataValidationRule(sheetId, {
      ranges: [{ start: { row: 3, col: 0 }, end: { row: 3, col: 0 } }],
      mode: "decimal",
      operator: "greaterThan",
      operand: 1,
      allowBlank: false,
    });
    expect(engine.setCellInput(sheetId, 3, 0, '=\"\"')).toMatchObject({
      ok: false,
      error: { code: "dataValidation" },
    });

    const restored = roundTripWorkbookDocument(engine.createPersistedState());
    expect(restored.sheets[sheetId]?.dataValidationRules).toMatchObject([
      {
        condition: {
          kind: "number",
          mode: "decimal",
          operator: "greaterThan",
          operand: { kind: "literal", value: 1 },
        },
        allowBlank: true,
      },
      {
        condition: {
          kind: "number",
          mode: "decimal",
          operator: "greaterThan",
          operand: { kind: "literal", value: 1 },
        },
        allowBlank: false,
      },
    ]);
  });

  it("evaluates formula operands relative to each validated cell", () => {
    const engine = createEngine();
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.writeCells([
      { kind: "input", sheetId, row: 0, col: 1, input: "2" },
      { kind: "input", sheetId, row: 1, col: 1, input: "5" },
      { kind: "input", sheetId, row: 2, col: 1, input: "8" },
      { kind: "input", sheetId, row: 0, col: 2, input: "1" },
    ]);
    expect(engine.addNumericDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 2, col: 0 } }],
      mode: "decimal",
      operator: "greaterThanOrEqual",
      operand: "=$B1+$C$1",
      allowBlank: false,
    })).toBe("dv-1");

    expect(engine.setCellInput(sheetId, 0, 0, "3")).toEqual({ ok: true });
    expect(engine.setCellInput(sheetId, 1, 0, "5")).toMatchObject({
      ok: false,
      error: { code: "dataValidation" },
    });
    expect(engine.setCellInput(sheetId, 1, 0, "6")).toEqual({ ok: true });
    expect(engine.setCellInput(sheetId, 2, 0, "9")).toEqual({ ok: true });

    expect(engine.getDataValidationRule(sheetId, { row: 2, col: 0 })?.condition)
      .toMatchObject({
        operand: { kind: "formula", formula: "=$B1+$C$1" },
        formulaAnchor: { row: 0, col: 0 },
      });
  });

  it("resolves both formula bounds against the complete batch preview", () => {
    const engine = createEngine();
    const sheetId = engine.getState().sheetOrder[0]!;
    expect(engine.addNumericDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      mode: "decimal",
      operator: "between",
      operand: "=B1",
      operand2: "=C1*2",
      allowBlank: false,
    })).toBe("dv-1");

    expect(engine.writeCells([
      { kind: "input", sheetId, row: 0, col: 1, input: "3" },
      { kind: "input", sheetId, row: 0, col: 2, input: "5" },
      { kind: "input", sheetId, row: 0, col: 0, input: "10" },
    ])).toEqual({ ok: true });

    expect(engine.writeCells([
      { kind: "input", sheetId, row: 0, col: 2, input: "4" },
      { kind: "input", sheetId, row: 0, col: 0, input: "9" },
    ])).toMatchObject({ ok: false, error: { code: "dataValidation" } });
    expect(engine.getCellData(sheetId, 0, 2)?.input).toBe("5");
  });

  it("treats broken, nonnumeric, and nonscalar operand formulas as invalid", () => {
    const malformedEngine = createEngine();
    const malformedSheetId = malformedEngine.getState().sheetOrder[0]!;
    expect(malformedEngine.addNumericDataValidationRule(malformedSheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      mode: "decimal",
      operator: "equal",
      operand: "=1+",
    })).toBeNull();

    const cases = ["=1/0", '=\"text\"', "=B1:C1"];
    for (const [row, operand] of cases.entries()) {
      const engine = createEngine();
      const sheetId = engine.getState().sheetOrder[0]!;
      expect(engine.addNumericDataValidationRule(sheetId, {
        ranges: [{ start: { row, col: 0 }, end: { row, col: 0 } }],
        mode: "decimal",
        operator: "equal",
        operand,
      })).toBe("dv-1");
      expect(engine.setCellInput(sheetId, row, 0, "1")).toMatchObject({
        ok: false,
        error: { code: "dataValidation" },
      });
    }
  });

  it("preserves the formula anchor when a rule is partially cleared", () => {
    const engine = createEngine();
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.writeCells([
      { kind: "input", sheetId, row: 0, col: 1, input: "2" },
      { kind: "input", sheetId, row: 1, col: 1, input: "7" },
    ]);
    engine.addNumericDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 2, col: 0 } }],
      mode: "decimal",
      operator: "equal",
      operand: "=B1",
    });
    expect(engine.clearDataValidationRules(sheetId, [
      { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } },
    ])).toBe(true);

    const remaining = engine.getDataValidationRule(sheetId, { row: 1, col: 0 });
    expect(remaining?.condition).toMatchObject({
      operand: { kind: "formula", formula: "=B1" },
      formulaAnchor: { row: 0, col: 0 },
    });
    expect(engine.setCellInput(sheetId, 1, 0, "7")).toEqual({ ok: true });
    expect(engine.setCellInput(sheetId, 1, 0, "2")).toMatchObject({ ok: false });
  });

  it("rewrites formula operands and anchors through structural and naming edits", () => {
    const engine = createEngine();
    const sheetId = engine.getState().sheetOrder[0]!;
    const sourceSheetId = engine.addSheet();
    engine.setCellInput(sourceSheetId, 0, 0, "6");
    expect(engine.defineNamedRange("Limit", {
      sheetId: sourceSheetId,
      start: { row: 0, col: 0 },
      end: { row: 0, col: 0 },
    })).toBe(true);
    engine.addNumericDataValidationRule(sheetId, {
      ranges: [{ start: { row: 1, col: 0 }, end: { row: 2, col: 0 } }],
      mode: "decimal",
      operator: "between",
      operand: "=B2",
      operand2: "=Limit+Sheet2!A1",
    });

    expect(engine.insertRows(sheetId, 0, 1)).toBe(true);
    expect(engine.renameNamedRange("Limit", "RenamedLimit")).toBe(true);
    expect(engine.renameSheet(sourceSheetId, "Inputs")).toBe(true);
    const condition = engine.getDataValidationRule(sheetId, { row: 2, col: 0 })?.condition;
    expect(condition).toMatchObject({
      operand: { kind: "formula", formula: "=B3" },
      operand2: { kind: "formula", formula: "=RenamedLimit+Inputs!A1" },
      formulaAnchor: { row: 2, col: 0 },
    });

    engine.setCellInput(sheetId, 2, 1, "2");
    expect(engine.setCellInput(sheetId, 2, 0, "6")).toEqual({ ok: true });
    expect(engine.setCellInput(sheetId, 2, 0, "13")).toMatchObject({ ok: false });

    const restored = roundTripWorkbookDocument(engine.createPersistedState());
    expect(restored.sheets[sheetId]?.dataValidationRules?.[0]?.condition).toMatchObject({
      operand: { kind: "formula", formula: "=B3" },
      operand2: { kind: "formula", formula: "=RenamedLimit+Inputs!A1" },
      formulaAnchor: { row: 2, col: 0 },
    });
  });

  it("resolves formula-defined names in validation operands", () => {
    const engine = createEngine();
    const sheetId = engine.getState().sheetOrder[0]!;
    expect(engine.defineNamedFormula("Limit", {
      refersTo: "=10",
      baseSheetId: sheetId,
    })).toBe(true);
    engine.addNumericDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      mode: "decimal",
      operator: "greaterThan",
      operand: "=Limit",
      allowBlank: false,
    });

    expect(engine.setCellInput(sheetId, 0, 0, "11")).toEqual({ ok: true });
    expect(engine.setCellInput(sheetId, 0, 0, "9")).toMatchObject({ ok: false });
  });

  it("rebases formula operands before deleting their anchor row", () => {
    const engine = createEngine();
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.writeCells([
      { kind: "input", sheetId, row: 0, col: 1, input: "1" },
      { kind: "input", sheetId, row: 1, col: 1, input: "2" },
      { kind: "input", sheetId, row: 2, col: 1, input: "3" },
    ]);
    engine.addNumericDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 2, col: 0 } }],
      mode: "decimal",
      operator: "between",
      operand: "=B1",
      operand2: "=B1+10",
      allowBlank: false,
    });

    expect(engine.deleteRows(sheetId, 0, 1)).toBe(true);
    expect(engine.getDataValidationRule(sheetId, { row: 0, col: 0 })?.condition)
      .toMatchObject({
        operand: { kind: "formula", formula: "=B1" },
        operand2: { kind: "formula", formula: "=B1+10" },
        formulaAnchor: { row: 0, col: 0 },
      });
    expect(engine.setCellInput(sheetId, 0, 0, "2")).toEqual({ ok: true });
    expect(engine.setCellInput(sheetId, 1, 0, "3")).toEqual({ ok: true });
  });

  it("enforces allow, warn, and reject numeric rules atomically in batch writes", () => {
    const engine = createEngine();
    const sheetId = engine.getState().sheetOrder[0]!;
    for (const [row, invalidBehavior] of (["allow", "warn", "reject"] as const).entries()) {
      engine.addNumericDataValidationRule(sheetId, {
        ranges: [{ start: { row, col: 0 }, end: { row, col: 0 } }],
        mode: "wholeNumber",
        operator: "greaterThan",
        operand: 0,
        invalidBehavior,
      });
    }

    expect(engine.writeCells([
      { kind: "input", sheetId, row: 0, col: 0, input: "-1" },
      { kind: "input", sheetId, row: 1, col: 0, input: "-1" },
    ])).toMatchObject({
      ok: true,
      warnings: [{ code: "dataValidationWarning", messageCode: "wholeNumberWarning" }],
    });
    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe("-1");
    expect(engine.getCellData(sheetId, 1, 0)?.input).toBe("-1");

    expect(engine.writeCells([
      { kind: "input", sheetId, row: 0, col: 0, input: "2" },
      { kind: "input", sheetId, row: 2, col: 0, input: "-1" },
    ])).toMatchObject({ ok: false, error: { code: "dataValidation" } });
    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe("-1");
    expect(engine.getCellData(sheetId, 2, 0)).toBeUndefined();
  });

  it("evaluates formula-backed numeric validation against the complete batch preview", () => {
    const engine = createEngine();
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.addNumericDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      mode: "decimal",
      operator: "equal",
      operand: 4,
    });

    expect(engine.writeCells([
      { kind: "input", sheetId, row: 0, col: 1, input: "2" },
      { kind: "input", sheetId, row: 0, col: 0, input: "=B1*2" },
    ])).toEqual({ ok: true });
    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe("=B1*2");
    expect(engine.getCellData(sheetId, 0, 1)?.input).toBe("2");

    expect(engine.writeCells([
      { kind: "input", sheetId, row: 0, col: 1, input: "3" },
      { kind: "input", sheetId, row: 0, col: 0, input: "=B1*2" },
    ])).toMatchObject({ ok: false, error: { code: "dataValidation" } });
    expect(engine.getCellData(sheetId, 0, 1)?.input).toBe("2");
  });

  it("shares one volatile timestamp between candidate previews and operand evaluation", () => {
    const engine = createEngine();
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.addNumericDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 1, col: 0 } }],
      mode: "decimal",
      operator: "equal",
      operand: "=NOW()",
      allowBlank: false,
    });

    expect(engine.setCellInput(sheetId, 0, 0, "=NOW()"))
      .toEqual({ ok: true });
    expect(engine.writeCells([
      { kind: "input", sheetId, row: 1, col: 0, input: "=NOW()" },
    ])).toEqual({ ok: true });
  });

  it("projects table expansion and calculated columns into formula batch validation", () => {
    const engine = createEngine();
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.writeCells([
      { kind: "input", sheetId, row: 0, col: 0, input: "Product" },
      { kind: "input", sheetId, row: 0, col: 1, input: "Qty" },
      { kind: "input", sheetId, row: 0, col: 2, input: "Price" },
      { kind: "input", sheetId, row: 0, col: 3, input: "Amount" },
      { kind: "input", sheetId, row: 1, col: 0, input: "Tea" },
      { kind: "input", sheetId, row: 1, col: 1, input: "2" },
      { kind: "input", sheetId, row: 1, col: 2, input: "5" },
      { kind: "input", sheetId, row: 2, col: 0, input: "Coffee" },
      { kind: "input", sheetId, row: 2, col: 1, input: "3" },
      { kind: "input", sheetId, row: 2, col: 2, input: "7" },
    ]);
    const table = engine.createTableFromRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 2, col: 3 },
    }, { name: "SalesData" });
    expect(table).not.toBeNull();
    expect(engine.setCellInput(sheetId, 1, 3, "=[@Qty]*[@Price]")).toEqual({ ok: true });
    expect(engine.addNumericDataValidationRule(sheetId, {
      ranges: [{ start: { row: 3, col: 3 }, end: { row: 3, col: 3 } }],
      mode: "decimal",
      operator: "equal",
      operand: 24,
    })).toBe("dv-1");

    expect(engine.writeCells([
      { kind: "input", sheetId, row: 3, col: 0, input: "Cake" },
      { kind: "input", sheetId, row: 3, col: 1, input: "4" },
      { kind: "input", sheetId, row: 3, col: 2, input: "6" },
      { kind: "input", sheetId, row: 3, col: 3, input: "=[@Qty]*[@Price]" },
    ])).toEqual({ ok: true });
    expect(engine.getTable("SalesData")?.range.end).toEqual({ row: 3, col: 3 });
    expect(engine.getCellData(sheetId, 3, 3)?.value).toMatchObject({ kind: "number", value: 24 });
  });

  it("does not preparse batch writes when no numeric validation targets are present", () => {
    const engine = createEngine();
    const sheetId = engine.getState().sheetOrder[0]!;
    const parseSpy = vi.spyOn(WorkbookKernel.prototype, "parseCellInput");

    expect(engine.writeCells([
      { kind: "input", sheetId, row: 0, col: 0, input: "1" },
      { kind: "input", sheetId, row: 0, col: 1, input: "2" },
      { kind: "input", sheetId, row: 0, col: 2, input: "3" },
    ])).toEqual({ ok: true });
    expect(parseSpy).toHaveBeenCalledTimes(3);
    parseSpy.mockRestore();
  });

  it("preparses only numeric targets when a mixed batch does not need formula previewing", () => {
    const engine = createEngine();
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.addNumericDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      mode: "wholeNumber",
      operator: "equal",
      operand: 1,
    });
    const parseSpy = vi.spyOn(WorkbookKernel.prototype, "parseCellInput");

    expect(engine.writeCells(Array.from({ length: 10 }, (_, row) => ({
      kind: "input" as const,
      sheetId,
      row,
      col: 0,
      input: String(row + 1),
    })))).toEqual({ ok: true });
    expect(parseSpy).toHaveBeenCalledTimes(11);
    parseSpy.mockRestore();
  });

  it("evaluates custom formulas relative to each validated cell against the proposed value", () => {
    const engine = createEngine();
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.writeCells([
      { kind: "input", sheetId, row: 0, col: 1, input: "5" },
      { kind: "input", sheetId, row: 1, col: 1, input: "10" },
      { kind: "input", sheetId, row: 2, col: 1, input: "15" },
    ]);
    expect(engine.addCustomFormulaDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 2, col: 0 } }],
      formula: "=A1<B1",
      allowBlank: false,
    })).toBe("dv-1");

    expect(engine.setCellInput(sheetId, 0, 0, "4")).toEqual({ ok: true });
    expect(engine.setCellInput(sheetId, 1, 0, "11")).toMatchObject({
      ok: false,
      error: {
        code: "dataValidation",
        conditionKind: "customFormula",
        messageCode: "customFormulaError",
      },
    });
    expect(engine.setCellInput(sheetId, 1, 0, "9")).toEqual({ ok: true });
    expect(engine.setCellInput(sheetId, 2, 0, "14")).toEqual({ ok: true });
    expect(engine.getDataValidationRule(sheetId, { row: 2, col: 0 })?.condition)
      .toEqual({
        kind: "customFormula",
        formula: "=A1<B1",
        formulaAnchor: { row: 0, col: 0 },
      });
  });

  it("uses Excel-compatible custom-formula truth, error, and allow-blank behavior", () => {
    const engine = createEngine();
    const sheetId = engine.getState().sheetOrder[0]!;
    const formulas = ["=TRUE", "=1", "=FALSE", "=0", "=1/0", '="ok"'] as const;
    formulas.forEach((formula, row) => {
      expect(engine.addCustomFormulaDataValidationRule(sheetId, {
        ranges: [{ start: { row, col: 0 }, end: { row, col: 0 } }],
        formula,
        allowBlank: false,
      })).toBe(`dv-${row + 1}`);
    });

    expect(engine.setCellInput(sheetId, 0, 0, "x")).toEqual({ ok: true });
    expect(engine.setCellInput(sheetId, 1, 0, "x")).toEqual({ ok: true });
    expect(engine.setCellInput(sheetId, 2, 0, "x")).toMatchObject({ ok: false });
    expect(engine.setCellInput(sheetId, 3, 0, "x")).toMatchObject({ ok: false });
    // Excel ignores validation while the custom validation formula is in error.
    expect(engine.setCellInput(sheetId, 4, 0, "x")).toEqual({ ok: true });
    expect(engine.setCellInput(sheetId, 5, 0, "x")).toEqual({ ok: true });

    expect(engine.addCustomFormulaDataValidationRule(sheetId, {
      ranges: [{ start: { row: 6, col: 0 }, end: { row: 6, col: 0 } }],
      formula: '=A7<>""',
      allowBlank: true,
    })).toBe("dv-7");
    expect(engine.setCellInput(sheetId, 6, 0, "")).toEqual({ ok: true });
    expect(engine.addCustomFormulaDataValidationRule(sheetId, {
      ranges: [{ start: { row: 7, col: 0 }, end: { row: 7, col: 0 } }],
      formula: '=A8<>""',
      allowBlank: false,
    })).toBe("dv-8");
    expect(engine.setCellInput(sheetId, 7, 0, "")).toMatchObject({
      ok: false,
      error: { code: "dataValidation" },
    });
    expect(engine.addCustomFormulaDataValidationRule(sheetId, {
      ranges: [{ start: { row: 8, col: 0 }, end: { row: 8, col: 0 } }],
      formula: "=1+",
    })).toBeNull();
  });

  it("validates custom formulas atomically against complete batch previews", () => {
    const engine = createEngine();
    const sheetId = engine.getState().sheetOrder[0]!;
    expect(engine.addCustomFormulaDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 2, col: 0 } }],
      formula: "=A1<=B1",
      allowBlank: false,
    })).toBe("dv-1");

    expect(engine.writeCells([
      { kind: "input", sheetId, row: 0, col: 1, input: "5" },
      { kind: "input", sheetId, row: 0, col: 0, input: "5" },
    ])).toEqual({ ok: true });
    expect(engine.writeCells([
      { kind: "input", sheetId, row: 0, col: 1, input: "4" },
      { kind: "input", sheetId, row: 0, col: 0, input: "5" },
    ])).toMatchObject({ ok: false, error: { code: "dataValidation" } });
    expect(engine.getCellData(sheetId, 0, 1)?.input).toBe("5");

    engine.addCustomFormulaDataValidationRule(sheetId, {
      ranges: [{ start: { row: 1, col: 0 }, end: { row: 1, col: 0 } }],
      formula: "=FALSE",
      invalidBehavior: "warn",
    });
    engine.addCustomFormulaDataValidationRule(sheetId, {
      ranges: [{ start: { row: 2, col: 0 }, end: { row: 2, col: 0 } }],
      formula: "=FALSE",
      invalidBehavior: "allow",
    });
    expect(engine.writeCells([
      { kind: "input", sheetId, row: 1, col: 0, input: "warn" },
      { kind: "input", sheetId, row: 2, col: 0, input: "allow" },
    ])).toMatchObject({
      ok: true,
      warnings: [{ messageCode: "customFormulaWarning" }],
    });
  });

  it("validates duplicate batch targets against their final blank state", () => {
    const engine = createEngine();
    const sheetId = engine.getState().sheetOrder[0]!;
    expect(engine.addCustomFormulaDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      formula: "=FALSE",
      allowBlank: true,
    })).toBe("dv-1");

    expect(engine.writeCells([
      { kind: "input", sheetId, row: 0, col: 0, input: "reject me" },
      { kind: "clear-input", sheetId, row: 0, col: 0 },
    ])).toEqual({ ok: true });
    expect(engine.getCellData(sheetId, 0, 0)).toMatchObject({
      input: "",
      value: null,
    });
  });

  it("previews table auto-expansion before direct custom-formula validation", () => {
    const engine = createEngine();
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.setCellInput(sheetId, 0, 0, "Qty");
    engine.setCellInput(sheetId, 0, 1, "Amount");
    engine.setCellInput(sheetId, 1, 0, "1");
    const table = engine.createTableFromRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 1, col: 1 },
    }, { name: "Orders" });
    expect(table).not.toBeNull();
    expect(engine.setCellInput(sheetId, 1, 1, "=[@Qty]*2")).toEqual({ ok: true });
    expect(engine.addCustomFormulaDataValidationRule(sheetId, {
      ranges: [{ start: { row: 2, col: 0 }, end: { row: 2, col: 0 } }],
      formula: "=B3=4",
      allowBlank: false,
    })).toBe("dv-1");

    expect(engine.setCellInput(sheetId, 2, 0, "2")).toEqual({ ok: true });
    expect(engine.getTable(table!.id)?.range.end).toEqual({ row: 2, col: 1 });
    expect(engine.getCellData(sheetId, 2, 0)?.input).toBe("2");
    expect(engine.getCellData(sheetId, 2, 1)).toMatchObject({
      input: "=[@Qty]*2",
      value: { kind: "number", value: 4 },
    });
  });

  it("rewrites structured references in validation formulas during table changes", () => {
    const engine = createEngine();
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.writeCells([
      { kind: "input", sheetId, row: 0, col: 0, input: "Item" },
      { kind: "input", sheetId, row: 0, col: 1, input: "Qty" },
      { kind: "input", sheetId, row: 1, col: 0, input: "1" },
      { kind: "input", sheetId, row: 1, col: 1, input: "2" },
    ]);
    const table = engine.createTableFromRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 1, col: 1 },
    }, { name: "Orders" });
    expect(table).not.toBeNull();
    const ruleId = engine.addCustomFormulaDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 4 }, end: { row: 0, col: 4 } }],
      formula: "=SUM(Orders[Item])<0",
      allowBlank: false,
    });
    expect(ruleId).toBe("dv-1");
    const getCondition = () => engine.getDataValidationRules(sheetId)
      .find((rule) => rule.id === ruleId)?.condition;

    expect(engine.setCellInput(sheetId, 0, 4, "x")).toMatchObject({ ok: false });
    expect(engine.renameTable(table!.id, "Purchases")).toBe(true);
    expect(getCondition()).toMatchObject({
      kind: "customFormula",
      formula: "=SUM(Purchases[Item])<0",
    });
    expect(engine.setCellInput(sheetId, 0, 4, "x")).toMatchObject({ ok: false });

    expect(engine.setCellInput(sheetId, 0, 0, "Product")).toEqual({ ok: true });
    expect(getCondition()).toMatchObject({
      kind: "customFormula",
      formula: "=SUM(Purchases[Product])<0",
    });
    expect(engine.setCellInput(sheetId, 0, 4, "x")).toMatchObject({ ok: false });

    expect(engine.deleteTableColumns(table!.id, 0)).not.toBeNull();
    expect(getCondition()).toMatchObject({
      kind: "customFormula",
      formula: "=SUM(#REF!)<0",
    });
  });

  it("uses rewritten validation formulas while previewing table header edits", () => {
    const engine = createEngine();
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.setCellInput(sheetId, 0, 0, "Item");
    engine.setCellInput(sheetId, 1, 0, "1");
    const table = engine.createTableFromRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 1, col: 0 },
    }, { name: "Orders" });
    expect(table).not.toBeNull();
    engine.addCustomFormulaDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      formula: "=SUM(Orders[Item])<0",
      allowBlank: false,
    });

    expect(engine.writeCells([
      { kind: "input", sheetId, row: 0, col: 0, input: "Product" },
    ])).toMatchObject({ ok: false, error: { code: "dataValidation" } });
    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe("Item");
    expect(engine.getTable(table!.id)?.columns[0]?.name).toBe("Item");
  });

  it("rewrites custom formulas and anchors through structural edits and native persistence", () => {
    const engine = createEngine();
    const sheetId = engine.getState().sheetOrder[0]!;
    const inputSheetId = engine.addSheet();
    engine.setCellInput(inputSheetId, 0, 0, "1");
    expect(engine.defineNamedRange("Limit", {
      sheetId: inputSheetId,
      start: { row: 0, col: 0 },
      end: { row: 0, col: 0 },
    })).toBe(true);
    expect(engine.addCustomFormulaDataValidationRule(sheetId, {
      ranges: [{ start: { row: 1, col: 0 }, end: { row: 2, col: 0 } }],
      formula: "=AND(A2<B2,Limit=Sheet2!A1)",
      allowBlank: false,
    })).toBe("dv-1");

    expect(engine.insertRows(sheetId, 0, 1)).toBe(true);
    expect(engine.renameNamedRange("Limit", "RenamedLimit")).toBe(true);
    expect(engine.renameSheet(inputSheetId, "Inputs")).toBe(true);
    expect(engine.getDataValidationRule(sheetId, { row: 2, col: 0 })?.condition)
      .toEqual({
        kind: "customFormula",
        formula: "=AND(A3<B3,RenamedLimit=Inputs!A1)",
        formulaAnchor: { row: 2, col: 0 },
      });
    expect(engine.deleteRows(sheetId, 2, 1)).toBe(true);
    expect(engine.getDataValidationRule(sheetId, { row: 2, col: 0 })?.condition)
      .toEqual({
        kind: "customFormula",
        formula: "=AND(A3<B3,RenamedLimit=Inputs!A2)",
        formulaAnchor: { row: 2, col: 0 },
      });

    const restored = roundTripWorkbookDocument(engine.createWorkbookDocument());
    expect(restored.sheets[sheetId]?.dataValidationRules?.[0]?.condition).toEqual({
      kind: "customFormula",
      formula: "=AND(A3<B3,RenamedLimit=Inputs!A2)",
      formulaAnchor: { row: 2, col: 0 },
    });
  });
});
