import { describe, expect, it, vi } from "vitest";
import { FORMULA_FUNCTION_PACKS as FULL_PRESET_FORMULA_FUNCTION_PACKS } from "@msheet/formula-packs-full-preset";
import {
  createPivotRangeSource,
  SpreadsheetEngine,
  type PersistenceAdapter,
  type WorkbookRangeDeleteCellsInput,
} from "../index";
import { unwrapCellValue } from "./helpers/cell-values";

const partialRange = {
  start: { row: 0, col: 0 },
  end: { row: 2, col: 1 },
};
const deleteUp = {
  start: { row: 1, col: 1 },
  end: { row: 1, col: 1 },
};

function expectRejectedAtomically(
  engine: SpreadsheetEngine,
  input: WorkbookRangeDeleteCellsInput,
): void {
  const before = engine.createDocumentSnapshot();
  const revision = engine.getRuntimeRevision();
  const listener = vi.fn();
  engine.subscribe(listener);
  expect(engine.deleteRangeCells(input)).toMatchObject({
    ok: false,
    error: { code: "deleteShiftConflict" },
  });
  expect(engine.createDocumentSnapshot()).toEqual(before);
  expect(engine.getRuntimeRevision()).toBe(revision);
  expect(listener).not.toHaveBeenCalled();
}

function createImplicitMultiTableDeleteFixture(
  persistence: PersistenceAdapter | null = null,
) {
  const engine = new SpreadsheetEngine({ cols: 8, persistence, rows: 8 });
  const sheetId = engine.getState().sheetOrder[0]!;
  const headers = ["First", "Removed", "Last"];
  headers.forEach((input, index) => {
    expect(engine.setCellInput(sheetId, 1, index + 1, input)).toEqual({ ok: true });
    expect(engine.setCellInput(sheetId, 4, index + 1, input)).toEqual({ ok: true });
  });
  const firstTable = engine.createTableFromRange(sheetId, {
    topLeft: { row: 1, col: 1 },
    bottomRight: { row: 2, col: 3 },
  }, { name: "T" });
  const secondTable = engine.createTableFromRange(sheetId, {
    topLeft: { row: 4, col: 1 },
    bottomRight: { row: 5, col: 3 },
  }, { name: "U" });
  expect(firstTable).not.toBeNull();
  expect(secondTable).not.toBeNull();
  return {
    deleteInput: {
      sheetId,
      range: { start: { row: 1, col: 2 }, end: { row: 2, col: 2 } },
      shift: "left",
    } satisfies WorkbookRangeDeleteCellsInput,
    engine,
    firstTable: firstTable!,
    ownerRanges: [
      { start: { row: 2, col: 1 }, end: { row: 2, col: 3 } },
      { start: { row: 5, col: 1 }, end: { row: 5, col: 3 } },
    ],
    secondTable: secondTable!,
    sheetId,
  };
}

function createSideBySideImplicitMultiTableDeleteFixture(
  persistence: PersistenceAdapter | null = null,
) {
  const engine = new SpreadsheetEngine({ cols: 10, persistence, rows: 6 });
  const sheetId = engine.getState().sheetOrder[0]!;
  const headers = ["First", "Removed", "Last"];
  headers.forEach((input, index) => {
    expect(engine.setCellInput(sheetId, 1, index + 1, input)).toEqual({ ok: true });
    expect(engine.setCellInput(sheetId, 1, index + 5, input)).toEqual({ ok: true });
  });
  const firstTable = engine.createTableFromRange(sheetId, {
    topLeft: { row: 1, col: 1 },
    bottomRight: { row: 2, col: 3 },
  }, { name: "T" });
  const secondTable = engine.createTableFromRange(sheetId, {
    topLeft: { row: 1, col: 5 },
    bottomRight: { row: 2, col: 7 },
  }, { name: "U" });
  expect(firstTable).not.toBeNull();
  expect(secondTable).not.toBeNull();
  return {
    deleteColumnInput: {
      sheetId,
      range: { start: { row: 1, col: 2 }, end: { row: 2, col: 2 } },
      shift: "left",
    } satisfies WorkbookRangeDeleteCellsInput,
    deleteTableInput: {
      sheetId,
      range: { start: { row: 1, col: 1 }, end: { row: 2, col: 3 } },
      shift: "left",
    } satisfies WorkbookRangeDeleteCellsInput,
    doomedOwnerRanges: [
      { start: { row: 2, col: 0 }, end: { row: 2, col: 3 } },
      { start: { row: 2, col: 5 }, end: { row: 2, col: 7 } },
    ],
    engine,
    firstTable: firstTable!,
    projectedDoomedOwnerRanges: [
      { start: { row: 2, col: 0 }, end: { row: 2, col: 0 } },
      { start: { row: 2, col: 2 }, end: { row: 2, col: 4 } },
    ],
    secondTable: secondTable!,
    sheetId,
    spanningOwnerRange: {
      start: { row: 2, col: 1 },
      end: { row: 2, col: 7 },
    },
  };
}

describe("Workbook atomic Delete Cells Shift Up/Left", () => {
  it.each([
    {
      shift: "up",
      range: { start: { row: 1, col: 1 }, end: { row: 1, col: 1 } },
      removed: { row: 1, col: 1 },
      survivor: { row: 2, col: 1 },
    },
    {
      shift: "left",
      range: { start: { row: 1, col: 1 }, end: { row: 1, col: 1 } },
      removed: { row: 1, col: 1 },
      survivor: { row: 1, col: 2 },
    },
  ] as const)("deletes and shifts $shift with exactly one publication", ({
    shift,
    range,
    removed,
    survivor,
  }) => {
    const save = vi.fn();
    const persistence: PersistenceAdapter = { load: () => null, save };
    const engine = new SpreadsheetEngine({ cols: 8, persistence, rows: 8 });
    const sheetId = engine.getState().sheetOrder[0]!;
    expect(engine.setCellInput(sheetId, removed.row, removed.col, "remove"))
      .toEqual({ ok: true });
    expect(engine.setCellInput(sheetId, survivor.row, survivor.col, "survive"))
      .toEqual({ ok: true });
    const revision = engine.getRuntimeRevision();
    const saveCount = save.mock.calls.length;
    const listener = vi.fn();
    engine.subscribe(listener);

    expect(engine.deleteRangeCells({ sheetId, range, shift })).toEqual({
      ok: true,
      changed: true,
    });
    expect(engine.getCellData(sheetId, removed.row, removed.col)?.input).toBe("survive");
    expect(engine.getCellData(sheetId, survivor.row, survivor.col)).toBeUndefined();
    expect(engine.getRuntimeRevision()).toBe(revision + 1);
    expect(listener).toHaveBeenCalledTimes(1);
    expect(save).toHaveBeenCalledTimes(saveCount + 1);
  });

  it.each(["up", "left"] as const)(
    "invalidates every durable formula owner when shift %s removes a table",
    (shift) => {
      const engine = new SpreadsheetEngine({ cols: 8, persistence: null, rows: 8 });
      const sheetId = engine.getState().sheetOrder[0]!;
      const auditSheetId = engine.addSheet();
      expect(engine.setCellInput(sheetId, 1, 1, "H")).toEqual({ ok: true });
      expect(engine.setCellInput(sheetId, 2, 1, "1")).toEqual({ ok: true });
      const removedTable = engine.createTableFromRange(sheetId, {
        topLeft: { row: 1, col: 1 },
        bottomRight: { row: 2, col: 1 },
      }, { name: "T" });
      expect(removedTable).not.toBeNull();

      expect(engine.setCellInput(auditSheetId, 0, 0, "=T[H]"))
        .toEqual({ ok: true });
      expect(engine.setCellInput(auditSheetId, 0, 1, "=T[#All]"))
        .toEqual({ ok: true });
      expect(engine.defineNamedFormula("TableFormulaOwner", {
        baseSheetId: auditSheetId,
        refersTo: "=T[H]",
      })).toBe(true);
      const conditionalFormatId = engine.addConditionalFormatRule(auditSheetId, {
        ranges: [{ start: { row: 1, col: 0 }, end: { row: 1, col: 0 } }],
        condition: { type: "formula", formula: "=T[H]>0" },
        format: { bold: true },
      });
      const customValidationId = engine.addCustomFormulaDataValidationRule(auditSheetId, {
        ranges: [{ start: { row: 2, col: 0 }, end: { row: 2, col: 0 } }],
        formula: "=T[H]>0",
      });
      const numericValidationId = engine.addNumericDataValidationRule(auditSheetId, {
        ranges: [{ start: { row: 3, col: 0 }, end: { row: 3, col: 0 } }],
        mode: "wholeNumber",
        operator: "greaterThan",
        operand: { kind: "formula", formula: "=T[H]" },
      });
      expect(conditionalFormatId).not.toBeNull();
      expect(customValidationId).not.toBeNull();
      expect(numericValidationId).not.toBeNull();

      expect(engine.setCellInput(auditSheetId, 0, 2, "Derived"))
        .toEqual({ ok: true });
      expect(engine.setCellInput(auditSheetId, 1, 2, "=T[H]"))
        .toEqual({ ok: true });
      const formulaTable = engine.createTableFromRange(auditSheetId, {
        topLeft: { row: 0, col: 2 },
        bottomRight: { row: 1, col: 2 },
      }, { name: "FormulaOwners" });
      expect(formulaTable).not.toBeNull();
      const formulaOwnerColumn = engine.getState()
        .tables[formulaTable!.id]!.columns[0]!;
      formulaOwnerColumn.calculatedFormula = "=T[H]";
      delete formulaOwnerColumn.calculatedFormulaOverrides;
      formulaOwnerColumn.total = {
        function: "sum",
        customFormula: "=T[H]",
      };

      expect(engine.deleteRangeCells({
        sheetId,
        range: { start: { row: 1, col: 1 }, end: { row: 2, col: 1 } },
        shift,
      })).toEqual({ ok: true, changed: true });

      expect(engine.getTable(removedTable!.id)).toBeUndefined();
      expect(engine.getCellData(auditSheetId, 0, 0)?.input).toBe("=#REF!");
      expect(engine.getCellData(auditSheetId, 0, 1)?.input).toBe("=#REF!");
      expect(engine.getNamedRange("TableFormulaOwner")?.refersTo).toBe("=#REF!");
      expect(engine.getSheet(auditSheetId)?.conditionalFormats?.find(
        (rule) => rule.id === conditionalFormatId,
      )?.condition).toEqual({ type: "formula", formula: "=#REF!>0" });
      expect(engine.getDataValidationRules(auditSheetId).find(
        (rule) => rule.id === customValidationId,
      )?.condition).toMatchObject({
        kind: "customFormula",
        formula: "=#REF!>0",
      });
      expect(engine.getDataValidationRules(auditSheetId).find(
        (rule) => rule.id === numericValidationId,
      )?.condition).toMatchObject({
        kind: "number",
        operand: { kind: "formula", formula: "=#REF!" },
      });
      expect(engine.getTable(formulaTable!.id)?.columns[0]).toMatchObject({
        calculatedFormula: "=#REF!",
        total: { function: "sum", customFormula: "=#REF!" },
      });
    },
  );

  it("rejects an implicit conditional-format formula shared by surviving ranges in different tables", () => {
    const save = vi.fn();
    const fixture = createImplicitMultiTableDeleteFixture({ load: () => null, save });
    const ruleId = fixture.engine.addConditionalFormatRule(fixture.sheetId, {
      ranges: fixture.ownerRanges,
      condition: { type: "formula", formula: "=[@Removed]>0" },
      format: { bold: true },
    });
    expect(ruleId).not.toBeNull();
    const before = fixture.engine.createDocumentSnapshot();
    const revision = fixture.engine.getRuntimeRevision();
    const saveCount = save.mock.calls.length;
    const listener = vi.fn();
    fixture.engine.subscribe(listener);

    expect(fixture.engine.deleteRangeCells(fixture.deleteInput)).toMatchObject({
      ok: false,
      error: { code: "deleteShiftConflict" },
    });

    expect(fixture.engine.createDocumentSnapshot()).toEqual(before);
    expect(fixture.engine.getRuntimeRevision()).toBe(revision);
    expect(fixture.engine.getSheet(fixture.sheetId)?.conditionalFormats?.find(
      (rule) => rule.id === ruleId,
    )?.condition).toEqual({ type: "formula", formula: "=[@Removed]>0" });
    expect(fixture.engine.getTable(fixture.firstTable.id)?.columns.map(
      (column) => column.name,
    )).toEqual(["First", "Removed", "Last"]);
    expect(fixture.engine.getTable(fixture.secondTable.id)?.columns.map(
      (column) => column.name,
    )).toEqual(["First", "Removed", "Last"]);
    expect(save).toHaveBeenCalledTimes(saveCount);
    expect(listener).not.toHaveBeenCalled();
  });

  it("rejects an implicit custom-validation formula shared by surviving ranges in different tables", () => {
    const save = vi.fn();
    const fixture = createImplicitMultiTableDeleteFixture({ load: () => null, save });
    const ruleId = fixture.engine.addCustomFormulaDataValidationRule(fixture.sheetId, {
      ranges: fixture.ownerRanges,
      formula: "=[@Removed]>0",
    });
    expect(ruleId).not.toBeNull();
    const before = fixture.engine.createDocumentSnapshot();
    const revision = fixture.engine.getRuntimeRevision();
    const saveCount = save.mock.calls.length;
    const listener = vi.fn();
    fixture.engine.subscribe(listener);

    expect(fixture.engine.deleteRangeCells(fixture.deleteInput)).toMatchObject({
      ok: false,
      error: { code: "deleteShiftConflict" },
    });

    expect(fixture.engine.createDocumentSnapshot()).toEqual(before);
    expect(fixture.engine.getRuntimeRevision()).toBe(revision);
    expect(fixture.engine.getDataValidationRules(fixture.sheetId).find(
      (rule) => rule.id === ruleId,
    )?.condition).toMatchObject({
      kind: "customFormula",
      formula: "=[@Removed]>0",
    });
    expect(fixture.engine.getTable(fixture.firstTable.id)?.columns.map(
      (column) => column.name,
    )).toEqual(["First", "Removed", "Last"]);
    expect(fixture.engine.getTable(fixture.secondTable.id)?.columns.map(
      (column) => column.name,
    )).toEqual(["First", "Removed", "Last"]);
    expect(save).toHaveBeenCalledTimes(saveCount);
    expect(listener).not.toHaveBeenCalled();
  });

  it("rejects one conditional-format range spanning two projected table contexts", () => {
    const save = vi.fn();
    const fixture = createSideBySideImplicitMultiTableDeleteFixture({
      load: () => null,
      save,
    });
    const ruleId = fixture.engine.addConditionalFormatRule(fixture.sheetId, {
      ranges: [fixture.spanningOwnerRange],
      condition: { type: "formula", formula: "=[@Removed]>0" },
      format: { bold: true },
    });
    expect(ruleId).not.toBeNull();
    const saveCount = save.mock.calls.length;

    expectRejectedAtomically(fixture.engine, fixture.deleteColumnInput);

    expect(fixture.engine.getSheet(fixture.sheetId)?.conditionalFormats?.find(
      (rule) => rule.id === ruleId,
    )).toMatchObject({
      ranges: [fixture.spanningOwnerRange],
      condition: { type: "formula", formula: "=[@Removed]>0" },
    });
    expect(save).toHaveBeenCalledTimes(saveCount);
  });

  it("rejects one data-validation range spanning two projected table contexts", () => {
    const save = vi.fn();
    const fixture = createSideBySideImplicitMultiTableDeleteFixture({
      load: () => null,
      save,
    });
    const ruleId = fixture.engine.addCustomFormulaDataValidationRule(fixture.sheetId, {
      ranges: [fixture.spanningOwnerRange],
      formula: "=[@Removed]>0",
    });
    expect(ruleId).not.toBeNull();
    const saveCount = save.mock.calls.length;

    expectRejectedAtomically(fixture.engine, fixture.deleteColumnInput);

    expect(fixture.engine.getDataValidationRules(fixture.sheetId).find(
      (rule) => rule.id === ruleId,
    )).toMatchObject({
      ranges: [fixture.spanningOwnerRange],
      condition: { kind: "customFormula", formula: "=[@Removed]>0" },
    });
    expect(save).toHaveBeenCalledTimes(saveCount);
  });

  it("preserves a conditional-format formula when its affected table context is deleted", () => {
    const fixture = createSideBySideImplicitMultiTableDeleteFixture();
    const ruleId = fixture.engine.addConditionalFormatRule(fixture.sheetId, {
      ranges: fixture.doomedOwnerRanges,
      condition: { type: "formula", formula: "=[@Removed]>0" },
      format: { bold: true },
    });
    expect(ruleId).not.toBeNull();

    expect(fixture.engine.deleteRangeCells(fixture.deleteTableInput)).toEqual({
      ok: true,
      changed: true,
    });

    expect(fixture.engine.getTable(fixture.firstTable.id)).toBeUndefined();
    expect(fixture.engine.getTable(fixture.secondTable.id)?.columns.map(
      (column) => column.name,
    )).toEqual(["First", "Removed", "Last"]);
    expect(fixture.engine.getSheet(fixture.sheetId)?.conditionalFormats?.find(
      (rule) => rule.id === ruleId,
    )).toMatchObject({
      ranges: fixture.projectedDoomedOwnerRanges,
      condition: { type: "formula", formula: "=[@Removed]>0" },
    });
  });

  it("preserves a data-validation formula when its affected table context is deleted", () => {
    const fixture = createSideBySideImplicitMultiTableDeleteFixture();
    const ruleId = fixture.engine.addCustomFormulaDataValidationRule(fixture.sheetId, {
      ranges: fixture.doomedOwnerRanges,
      formula: "=[@Removed]>0",
    });
    expect(ruleId).not.toBeNull();

    expect(fixture.engine.deleteRangeCells(fixture.deleteTableInput)).toEqual({
      ok: true,
      changed: true,
    });

    expect(fixture.engine.getTable(fixture.firstTable.id)).toBeUndefined();
    expect(fixture.engine.getTable(fixture.secondTable.id)?.columns.map(
      (column) => column.name,
    )).toEqual(["First", "Removed", "Last"]);
    expect(fixture.engine.getDataValidationRules(fixture.sheetId).find(
      (rule) => rule.id === ruleId,
    )).toMatchObject({
      ranges: fixture.projectedDoomedOwnerRanges,
      condition: { kind: "customFormula", formula: "=[@Removed]>0" },
    });
  });

  it("still invalidates implicit rule formulas owned by one table context", () => {
    const fixture = createImplicitMultiTableDeleteFixture();
    const conditionalFormatId = fixture.engine.addConditionalFormatRule(
      fixture.sheetId,
      {
        ranges: [fixture.ownerRanges[0]!],
        condition: { type: "formula", formula: "=[@Removed]>0" },
        format: { bold: true },
      },
    );
    const validationId = fixture.engine.addCustomFormulaDataValidationRule(
      fixture.sheetId,
      {
        ranges: [fixture.ownerRanges[0]!],
        formula: "=[@Removed]>0",
      },
    );
    expect(conditionalFormatId).not.toBeNull();
    expect(validationId).not.toBeNull();

    expect(fixture.engine.deleteRangeCells(fixture.deleteInput)).toEqual({
      ok: true,
      changed: true,
    });

    expect(fixture.engine.getSheet(fixture.sheetId)?.conditionalFormats?.find(
      (rule) => rule.id === conditionalFormatId,
    )?.condition).toEqual({ type: "formula", formula: "=#REF!>0" });
    expect(fixture.engine.getDataValidationRules(fixture.sheetId).find(
      (rule) => rule.id === validationId,
    )?.condition).toMatchObject({ kind: "customFormula", formula: "=#REF!>0" });
    expect(fixture.engine.getTable(fixture.firstTable.id)?.columns.map(
      (column) => column.name,
    )).toEqual(["First", "Last"]);
    expect(fixture.engine.getTable(fixture.secondTable.id)?.columns.map(
      (column) => column.name,
    )).toEqual(["First", "Removed", "Last"]);
  });

  it("applies intentional fully-contained deletion effects through every owner transformer", () => {
    const engine = new SpreadsheetEngine({ cols: 8, persistence: null, rows: 8 });
    const sheetId = engine.getState().sheetOrder[0]!;
    const ownedRange = {
      start: { row: 1, col: 1 },
      end: { row: 2, col: 1 },
    };
    expect(engine.setCellInput(sheetId, 1, 1, "remove")).toEqual({ ok: true });
    expect(engine.setCellInput(sheetId, 2, 1, "survive")).toEqual({ ok: true });
    expect(engine.setCellInput(sheetId, 0, 3, "=B2")).toEqual({ ok: true });
    expect(engine.setCellInput(sheetId, 1, 3, "=SUM(B2:B3)")).toEqual({ ok: true });
    expect(engine.setCellInput(sheetId, 2, 3, "link")).toEqual({ ok: true });
    expect(engine.setCellHyperlink(sheetId, 2, 3, {
      kind: "range",
      sheetId,
      range: ownedRange,
    })).toBe(true);
    expect(engine.defineNamedRange("Owned", {
      sheetId,
      start: ownedRange.start,
      end: ownedRange.end,
    })).toBe(true);
    expect(engine.addConditionalFormatRule(sheetId, {
      ranges: [ownedRange],
      condition: { type: "formula", formula: "=SUM(B2:B3)>0" },
      format: { bold: true },
    })).not.toBeNull();
    expect(engine.addListDataValidationRule(sheetId, {
      ranges: [ownedRange],
      values: ["survive"],
    })).not.toBeNull();
    expect(engine.setWorksheetPrintSettings(sheetId, {
      printArea: [ownedRange],
    })).toBe(true);
    const chart = engine.createChartSheetObject(sheetId, {
      anchor: { cell: { row: 5, col: 5 } },
      chart: {
        source: {
          kind: "range",
          sheetId,
          range: ownedRange,
          orientation: "columns",
        },
      },
    });
    expect(chart).not.toBeNull();

    expect(engine.deleteRangeCells({ sheetId, range: deleteUp, shift: "up" }))
      .toEqual({ ok: true, changed: true });
    const projected = {
      start: { row: 1, col: 1 },
      end: { row: 1, col: 1 },
    };
    expect(engine.getCellData(sheetId, 1, 1)?.input).toBe("survive");
    expect(engine.getCellData(sheetId, 0, 3)?.input).toBe("=#REF!");
    expect(engine.getCellData(sheetId, 1, 3)?.input).toBe("=SUM(B2:B2)");
    expect(engine.getCellData(sheetId, 2, 3)?.hyperlink).toMatchObject({
      kind: "range",
      range: projected,
    });
    expect(engine.getNamedRange("Owned", sheetId)).toMatchObject(projected);
    expect(engine.getSheet(sheetId)?.conditionalFormats?.[0]?.ranges).toEqual([projected]);
    expect(engine.getDataValidationRules(sheetId)[0]?.ranges).toEqual([projected]);
    expect(engine.getWorksheetPrintSettings(sheetId)?.printArea).toEqual([projected]);
    expect(engine.getSheetObject(chart!.id)?.chart?.source).toMatchObject({
      kind: "range",
      range: projected,
    });
  });

  it.each(["up", "left"] as const)(
    "ignores partially referencing formula and hyperlink owners deleted by shift %s",
    (shift) => {
      const engine = new SpreadsheetEngine({ cols: 8, persistence: null, rows: 8 });
      const sheetId = engine.getState().sheetOrder[0]!;
      const survivor = shift === "up" ? { row: 2, col: 1 } : { row: 1, col: 2 };
      expect(engine.setCellInput(sheetId, 1, 1, "=SUM(A1:B3)"))
        .toEqual({ ok: true });
      expect(engine.setCellHyperlink(sheetId, 1, 1, {
        kind: "range",
        sheetId,
        range: partialRange,
      })).toBe(true);
      expect(engine.setCellInput(sheetId, survivor.row, survivor.col, "survivor"))
        .toEqual({ ok: true });

      expect(engine.deleteRangeCells({ sheetId, range: deleteUp, shift }))
        .toEqual({ ok: true, changed: true });
      expect(engine.getCellData(sheetId, 1, 1)).toMatchObject({ input: "survivor" });
      expect(engine.getCellData(sheetId, 1, 1)?.hyperlink).toBeUndefined();
    },
  );

  it.each(["up", "left"] as const)(
    "ignores partially referencing conditional-format and validation rules fully deleted by shift %s",
    (shift) => {
      const engine = new SpreadsheetEngine({ cols: 8, persistence: null, rows: 8 });
      const sheetId = engine.getState().sheetOrder[0]!;
      expect(engine.addConditionalFormatRule(sheetId, {
        ranges: [deleteUp],
        condition: { type: "formula", formula: "=SUM(A1:B3)>0" },
        format: { bold: true },
      })).not.toBeNull();
      expect(engine.addListDataValidationRule(sheetId, {
        ranges: [deleteUp],
        source: { kind: "range", sheetId, range: partialRange },
      })).not.toBeNull();
      expect(engine.addCustomFormulaDataValidationRule(sheetId, {
        ranges: [deleteUp],
        formula: "=SUM(A1:B3)>0",
      })).not.toBeNull();

      expect(engine.deleteRangeCells({ sheetId, range: deleteUp, shift }))
        .toEqual({ ok: true, changed: true });
      expect(engine.getSheet(sheetId)?.conditionalFormats).toEqual([]);
      expect(engine.getDataValidationRules(sheetId)).toEqual([]);
    },
  );

  it.each(["up", "left"] as const)(
    "ignores partially referencing calculated owners in a table deleted by shift %s",
    (shift) => {
      const engine = new SpreadsheetEngine({ cols: 8, persistence: null, rows: 8 });
      const sheetId = engine.getState().sheetOrder[0]!;
      const tableRange = {
        topLeft: { row: 1, col: 1 },
        bottomRight: { row: 2, col: 2 },
      };
      expect(engine.setCellInput(sheetId, 1, 1, "First"))
        .toEqual({ ok: true });
      expect(engine.setCellInput(sheetId, 1, 2, "Second"))
        .toEqual({ ok: true });
      const table = engine.createTableFromRange(sheetId, tableRange);
      expect(table).not.toBeNull();
      const durableTable = engine.getState().tables[table!.id]!;
      durableTable.columns[0]!.calculatedFormula = "=SUM(A1:B3)";
      durableTable.columns[0]!.total = {
        function: "sum",
        customFormula: "=SUM(A1:B3)",
      };

      expect(engine.deleteRangeCells({
        sheetId,
        range: { start: tableRange.topLeft, end: tableRange.bottomRight },
        shift,
      })).toEqual({ ok: true, changed: true });
      expect(engine.getTable(table!.id)).toBeUndefined();
    },
  );

  it("ignores a partial formula owned only by a deleted table column", () => {
    const engine = new SpreadsheetEngine({ cols: 8, persistence: null, rows: 8 });
    const sheetId = engine.getState().sheetOrder[0]!;
    ["First", "Removed", "Last"].forEach((input, index) => {
      expect(engine.setCellInput(sheetId, 1, index + 1, input))
        .toEqual({ ok: true });
    });
    const table = engine.createTableFromRange(sheetId, {
      topLeft: { row: 1, col: 1 },
      bottomRight: { row: 2, col: 3 },
    });
    expect(table).not.toBeNull();
    const [firstId, removedId, lastId] = table!.columns.map((column) => column.id);
    const removedColumn = engine.getState().tables[table!.id]!.columns[1]!;
    removedColumn.calculatedFormula = "=SUM(A1:B3)";
    removedColumn.total = { function: "sum", customFormula: "=SUM(A1:B3)" };

    expect(engine.deleteRangeCells({
      sheetId,
      range: { start: { row: 1, col: 2 }, end: { row: 2, col: 2 } },
      shift: "left",
    })).toEqual({ ok: true, changed: true });
    expect(engine.getTable(table!.id)?.columns.map((column) => column.id))
      .toEqual([firstId, lastId]);
    expect(engine.getTable(table!.id)?.columns.some((column) => column.id === removedId))
      .toBe(false);
  });

  it.each(["up", "left"] as const)(
    "ignores partial chart references when the anchored chart is deleted by shift %s",
    (shift) => {
      const engine = new SpreadsheetEngine({ cols: 8, persistence: null, rows: 8 });
      const sheetId = engine.getState().sheetOrder[0]!;
      const chart = engine.createChartSheetObject(sheetId, {
        anchor: { cell: { row: 1, col: 1 } },
        chart: {
          source: {
            kind: "range",
            sheetId,
            range: partialRange,
            orientation: "columns",
          },
        },
      });
      expect(chart).not.toBeNull();

      expect(engine.deleteRangeCells({ sheetId, range: deleteUp, shift }))
        .toEqual({ ok: true, changed: true });
      expect(engine.getSheetObject(chart!.id)).toBeUndefined();
    },
  );

  it.each(["up", "left"] as const)(
    "still rejects a surviving table formula owner with a partial range on shift %s",
    (shift) => {
      const engine = new SpreadsheetEngine({ cols: 8, persistence: null, rows: 8 });
      const sheetId = engine.getState().sheetOrder[0]!;
      expect(engine.setCellInput(sheetId, 3, 4, "Header"))
        .toEqual({ ok: true });
      const table = engine.createTableFromRange(sheetId, {
        topLeft: { row: 3, col: 4 },
        bottomRight: { row: 4, col: 4 },
      });
      expect(table).not.toBeNull();
      engine.getState().tables[table!.id]!.columns[0]!.calculatedFormula = "=SUM(A1:B3)";

      expectRejectedAtomically(engine, { sheetId, range: deleteUp, shift });
    },
  );

  it.each(["up", "left"] as const)(
    "detaches a table-backed chart when shift %s removes the whole table",
    (shift) => {
      const engine = new SpreadsheetEngine({ cols: 8, persistence: null, rows: 8 });
      const sheetId = engine.getState().sheetOrder[0]!;
      const chartSheetId = engine.addSheet();
      [["Category", "Value"], ["A", "10"]].forEach((row, rowIndex) => {
        row.forEach((input, colIndex) => {
          expect(engine.setCellInput(sheetId, rowIndex + 1, colIndex + 1, input))
            .toEqual({ ok: true });
        });
      });
      const table = engine.createTableFromRange(sheetId, {
        topLeft: { row: 1, col: 1 },
        bottomRight: { row: 2, col: 2 },
      });
      expect(table).not.toBeNull();
      const chart = engine.createChartSheetObject(chartSheetId, {
        anchor: { cell: { row: 0, col: 0 } },
        chart: {
          source: {
            kind: "table",
            tableId: table!.id,
            columnIds: table!.columns.map((column) => column.id),
            orientation: "columns",
          },
        },
      });
      expect(engine.getResolvedChartData(chart!.id)).not.toBeNull();

      expect(engine.deleteRangeCells({
        sheetId,
        range: { start: { row: 1, col: 1 }, end: { row: 2, col: 2 } },
        shift,
      })).toEqual({ ok: true, changed: true });
      expect(engine.getTable(table!.id)).toBeUndefined();
      expect(engine.getSheetObject(chart!.id)?.chart?.source).toBeUndefined();
      expect(engine.getResolvedChartData(chart!.id)).toBeNull();
    },
  );

  it("reconciles explicit table chart columns when shift left removes a table column", () => {
    const engine = new SpreadsheetEngine({ cols: 8, persistence: null, rows: 8 });
    const sheetId = engine.getState().sheetOrder[0]!;
    [["Category", "Region", "Value"], ["A", "North", "10"]].forEach(
      (row, rowIndex) => row.forEach((input, colIndex) => {
        expect(engine.setCellInput(sheetId, rowIndex + 1, colIndex + 1, input))
          .toEqual({ ok: true });
      }),
    );
    const table = engine.createTableFromRange(sheetId, {
      topLeft: { row: 1, col: 1 },
      bottomRight: { row: 2, col: 3 },
    });
    expect(table).not.toBeNull();
    const [categoryId, removedId, valueId] = table!.columns.map((column) => column.id);
    const survivingChart = engine.createChartSheetObject(sheetId, {
      anchor: { cell: { row: 0, col: 5 } },
      chart: {
        source: {
          kind: "table",
          tableId: table!.id,
          columnIds: [categoryId!, removedId!, valueId!],
          orientation: "columns",
        },
      },
    });
    const detachedChart = engine.createChartSheetObject(sheetId, {
      anchor: { cell: { row: 3, col: 5 } },
      chart: {
        source: {
          kind: "table",
          tableId: table!.id,
          columnIds: [removedId!],
          orientation: "columns",
        },
      },
    });

    expect(engine.deleteRangeCells({
      sheetId,
      range: { start: { row: 1, col: 2 }, end: { row: 2, col: 2 } },
      shift: "left",
    })).toEqual({ ok: true, changed: true });
    expect(engine.getTable(table!.id)?.columns.map((column) => column.id))
      .toEqual([categoryId, valueId]);
    expect(engine.getSheetObject(survivingChart!.id)?.chart?.source).toEqual({
      kind: "table",
      tableId: table!.id,
      columnIds: [categoryId, valueId],
      orientation: "columns",
    });
    expect(engine.getResolvedChartData(survivingChart!.id)).toMatchObject({
      categories: ["A"],
      series: [{ name: "Value", values: [10] }],
    });
    expect(engine.getSheetObject(detachedChart!.id)?.chart?.source).toBeUndefined();
    expect(engine.getResolvedChartData(detachedChart!.id)).toBeNull();
  });

  it.each([
    {
      shift: "up" as const,
      merge: { topLeft: { row: 1, col: 1 }, bottomRight: { row: 2, col: 1 } },
    },
    {
      shift: "left" as const,
      merge: { topLeft: { row: 1, col: 1 }, bottomRight: { row: 1, col: 2 } },
    },
  ])("drops a merge collapsed to one cell by shift $shift", ({ shift, merge }) => {
    const engine = new SpreadsheetEngine({ cols: 8, persistence: null, rows: 8 });
    const sheetId = engine.getState().sheetOrder[0]!;
    expect(engine.mergeRange(sheetId, merge)).toEqual({ ok: true, changed: true });

    expect(engine.deleteRangeCells({ sheetId, range: deleteUp, shift }))
      .toEqual({ ok: true, changed: true });
    expect(engine.getSheet(sheetId)?.merges).toEqual({});
  });

  it.each(([
    "up",
    "left",
  ] as const).flatMap((shift) => ([
    "cell formula",
    "conditional-format range",
    "data-validation range",
    "data-validation list source",
    "named range",
    "range hyperlink",
    "print area",
    "chart range",
  ] as const).map((owner) => ({ owner, shift }))))(
    "rejects a partially lane-crossing $owner on shift $shift",
    ({ owner, shift }) => {
    const engine = new SpreadsheetEngine({ cols: 8, persistence: null, rows: 8 });
    const sheetId = engine.getState().sheetOrder[0]!;
    expect(engine.setCellInput(sheetId, 1, 1, "remove")).toEqual({ ok: true });
    if (owner === "cell formula") {
      expect(engine.setCellInput(sheetId, 0, 4, "=SUM(A1:B3)"))
        .toEqual({ ok: true });
    } else if (owner === "conditional-format range") {
      expect(engine.addConditionalFormatRule(sheetId, {
        ranges: [partialRange],
        condition: { type: "text", operator: "contains", value: "x" },
        format: { bold: true },
      })).not.toBeNull();
    } else if (owner === "data-validation range") {
      expect(engine.addListDataValidationRule(sheetId, {
        ranges: [partialRange],
        values: ["x"],
      })).not.toBeNull();
    } else if (owner === "data-validation list source") {
      expect(engine.addListDataValidationRule(sheetId, {
        ranges: [{ start: { row: 0, col: 4 }, end: { row: 0, col: 4 } }],
        source: { kind: "range", sheetId, range: partialRange },
      })).not.toBeNull();
    } else if (owner === "named range") {
      expect(engine.defineNamedRange("Partial", {
        sheetId,
        start: partialRange.start,
        end: partialRange.end,
      })).toBe(true);
    } else if (owner === "range hyperlink") {
      expect(engine.setCellInput(sheetId, 0, 4, "link")).toEqual({ ok: true });
      expect(engine.setCellHyperlink(sheetId, 0, 4, {
        kind: "range",
        sheetId,
        range: partialRange,
      })).toBe(true);
    } else if (owner === "print area") {
      expect(engine.setWorksheetPrintSettings(sheetId, { printArea: [partialRange] }))
        .toBe(true);
    } else {
      expect(engine.createChartSheetObject(sheetId, {
        anchor: { cell: { row: 5, col: 5 } },
        chart: {
          source: {
            kind: "range",
            sheetId,
            range: partialRange,
            orientation: "columns",
          },
        },
      })).not.toBeNull();
    }

      expectRejectedAtomically(engine, { sheetId, range: deleteUp, shift });
    },
  );

  it.each([
    ["locked lane", null],
    ["partly editable lane", {
      start: { row: 1, col: 1 },
      end: { row: 6, col: 1 },
    }],
  ] as const)("rejects a protected %s even when row/column delete permissions exist", (
    _label,
    editableRange,
  ) => {
    const engine = new SpreadsheetEngine({ cols: 8, persistence: null, rows: 8 });
    const sheetId = engine.getState().sheetOrder[0]!;
    expect(engine.setCellInput(sheetId, 1, 1, "remove")).toEqual({ ok: true });
    expect(engine.setWorksheetProtection(sheetId, {
      permissions: { deleteRows: true, deleteColumns: true },
      ...(editableRange
        ? {
            editableRanges: [{
              name: "Partial lane",
              ranges: [editableRange],
              access: { kind: "open" as const },
            }],
          }
        : {}),
    })).toBe(true);
    expectRejectedAtomically(engine, { sheetId, range: deleteUp, shift: "up" });
  });

  it("allows a protected delete when the complete affected lane is openly editable", () => {
    const engine = new SpreadsheetEngine({ cols: 8, persistence: null, rows: 8 });
    const sheetId = engine.getState().sheetOrder[0]!;
    expect(engine.setCellInput(sheetId, 1, 1, "remove")).toEqual({ ok: true });
    expect(engine.setCellInput(sheetId, 2, 1, "survive")).toEqual({ ok: true });
    expect(engine.setWorksheetProtection(sheetId, {
      editableRanges: [{
        name: "Complete lane",
        ranges: [{ start: { row: 1, col: 1 }, end: { row: 7, col: 1 } }],
        access: { kind: "open" },
      }],
    })).toBe(true);

    expect(engine.deleteRangeCells({ sheetId, range: deleteUp, shift: "up" }))
      .toEqual({ ok: true, changed: true });
    expect(engine.getCellData(sheetId, 1, 1)?.input).toBe("survive");
  });

  it.each([
    ["null", () => null, "invalidDeleteInput"],
    ["unknown key", (base: WorkbookRangeDeleteCellsInput) => ({ ...base, extra: true }), "invalidDeleteInput"],
    ["diagonal shift", (base: WorkbookRangeDeleteCellsInput) => ({ ...base, shift: "diagonal" }), "invalidDeleteInput"],
    ["top-level keys", (base: WorkbookRangeDeleteCellsInput) => new Proxy(base, {
      ownKeys: () => { throw new Error("hostile keys"); },
    }), "invalidDeleteInput"],
    ["revoked outer proxy", (base: WorkbookRangeDeleteCellsInput) => {
      const hostile = Proxy.revocable(base, {});
      hostile.revoke();
      return hostile.proxy;
    }, "invalidDeleteInput"],
    ["sheet getter", (base: WorkbookRangeDeleteCellsInput) => Object.defineProperty(
      { ...base },
      "sheetId",
      { enumerable: true, get: () => { throw new Error("hostile sheet"); } },
    ), "invalidDeleteInput"],
    ["range getter", (base: WorkbookRangeDeleteCellsInput) => Object.defineProperty(
      { ...base },
      "range",
      { enumerable: true, get: () => { throw new Error("hostile range"); } },
    ), "invalidTargetRange"],
    ["nested range getter", (base: WorkbookRangeDeleteCellsInput) => ({
      ...base,
      range: Object.defineProperty(
        { end: base.range.end },
        "start",
        { enumerable: true, get: () => { throw new Error("hostile start"); } },
      ),
    }), "invalidTargetRange"],
    ["shift getter", (base: WorkbookRangeDeleteCellsInput) => Object.defineProperty(
      { ...base },
      "shift",
      { enumerable: true, get: () => { throw new Error("hostile shift"); } },
    ), "invalidDeleteInput"],
  ] as const)("totalizes hostile %s input without publishing", (_label, makeInput, code) => {
    const save = vi.fn();
    const engine = new SpreadsheetEngine({
      cols: 8,
      persistence: { load: () => null, save },
      rows: 8,
    });
    const sheetId = engine.getState().sheetOrder[0]!;
    expect(engine.setCellInput(sheetId, 1, 1, "remove")).toEqual({ ok: true });
    const base: WorkbookRangeDeleteCellsInput = {
      sheetId,
      range: deleteUp,
      shift: "up",
    };
    const input = makeInput(base);
    const before = engine.createDocumentSnapshot();
    const revision = engine.getRuntimeRevision();
    const saveCount = save.mock.calls.length;
    const listener = vi.fn();
    engine.subscribe(listener);

    expect(engine.deleteRangeCells(
      input as unknown as WorkbookRangeDeleteCellsInput,
    )).toMatchObject({ ok: false, error: { code } });
    expect(engine.createDocumentSnapshot()).toEqual(before);
    expect(engine.getRuntimeRevision()).toBe(revision);
    expect(listener).not.toHaveBeenCalled();
    expect(save).toHaveBeenCalledTimes(saveCount);
  });

  it.each(["__proto__", "constructor", "toString"] as const)(
    "rejects inherited worksheet id %s as missing without publishing",
    (reservedSheetId) => {
      const save = vi.fn();
      const engine = new SpreadsheetEngine({
        cols: 8,
        persistence: { load: () => null, save },
        rows: 8,
      });
      const documentBefore = engine.createDocumentSnapshot();
      const revisionBefore = engine.getRuntimeRevision();
      const saveCountBefore = save.mock.calls.length;
      const listener = vi.fn();
      const unsubscribe = engine.subscribe(listener);

      expect(engine.deleteRangeCells({
        sheetId: reservedSheetId,
        range: deleteUp,
        shift: "up",
      })).toEqual({
        ok: false,
        error: {
          code: "missingTargetSheet",
          message: "The delete-cells worksheet no longer exists.",
        },
      });

      unsubscribe();
      expect(engine.createDocumentSnapshot()).toEqual(documentBefore);
      expect(engine.getRuntimeRevision()).toBe(revisionBefore);
      expect(save).toHaveBeenCalledTimes(saveCountBefore);
      expect(listener).not.toHaveBeenCalled();
    },
  );

  it("rolls back document, volatile formulas, Pivot runtime, and publication on persistence failure", () => {
    let fail = false;
    const attemptedState: {
      current: Parameters<PersistenceAdapter["save"]>[0] | null;
    } = { current: null };
    const persistence: PersistenceAdapter = {
      load: () => null,
      save: (state) => {
        if (fail) {
          attemptedState.current = state;
          throw new Error("disk unavailable");
        }
      },
    };
    let randomCall = 0;
    const random = vi.spyOn(Math, "random").mockImplementation(() => {
      randomCall += 1;
      return randomCall / 10;
    });
    const engine = new SpreadsheetEngine({
      cols: 10,
      formulaFunctionPacks: FULL_PRESET_FORMULA_FUNCTION_PACKS,
      includeDefaultFormulaFunctionPacks: false,
      persistence,
      rows: 20,
    });
    const sheetId = engine.getState().sheetOrder[0]!;
    const reportSheetId = engine.addSheet();
    expect(engine.setCellInput(sheetId, 0, 0, "remove")).toEqual({ ok: true });
    expect(engine.setCellInput(sheetId, 1, 0, "survive")).toEqual({ ok: true });
    expect(engine.setCellInput(sheetId, 0, 3, "=RAND()"))
      .toEqual({ ok: true });
    const values = [["Region", "Sales"], ["East", "10"], ["West", "20"]];
    values.forEach((row, rowIndex) => row.forEach((value, colIndex) => {
      expect(engine.setCellInput(sheetId, 4 + rowIndex, 4 + colIndex, value))
        .toEqual({ ok: true });
    }));
    const sourceId = "delete-cells-pivot-source";
    expect(engine.addPivotSource(createPivotRangeSource({
      id: sourceId,
      sheetId,
      range: { start: { row: 4, col: 4 }, end: { row: 6, col: 5 } },
      refreshPolicy: "onSourceChange",
    }))).not.toBeNull();
    const pivot = engine.createPivotTable({
      anchor: { row: 2, col: 0 },
      definition: {
        columnFieldIds: [],
        filters: [],
        measures: [{
          caption: "Sum of Sales",
          id: "sales-sum",
          sourceFieldId: `${sourceId}:field:2`,
          summarizeBy: "sum",
        }],
        rowFieldIds: [`${sourceId}:field:1`],
      },
      sheetId: reportSheetId,
      sourceId,
    });
    expect(pivot.ok).toBe(true);
    if (!pivot.ok) return;
    const before = engine.createDocumentSnapshot();
    const volatileBefore = unwrapCellValue(
      engine.getCellData(sheetId, 0, 3)?.value ?? null,
    );
    expect(typeof volatileBefore).toBe("number");
    const pivotBefore = engine.getPivotTableResultState(pivot.pivotTable.id);
    const revision = engine.getRuntimeRevision();
    const listener = vi.fn();
    engine.subscribe(listener);
    fail = true;

    expect(() => engine.deleteRangeCells({
      sheetId: reportSheetId,
      range: { start: { row: 0, col: 0 }, end: { row: 0, col: 9 } },
      shift: "up",
    })).toThrow("disk unavailable");
    expect(attemptedState.current?.pivotTables?.[pivot.pivotTable.id]?.anchor).toEqual({
      row: 1,
      col: 0,
    });
    expect(engine.createDocumentSnapshot()).toEqual(before);
    expect(unwrapCellValue(engine.getCellData(sheetId, 0, 3)?.value ?? null))
      .toEqual(volatileBefore);
    expect(engine.getPivotTableResultState(pivot.pivotTable.id)).toEqual(pivotBefore);
    expect(engine.getRuntimeRevision()).toBe(revision);
    expect(listener).not.toHaveBeenCalled();
    random.mockRestore();
  });
});
