import {
  SpreadsheetEngine,
  type PersistenceAdapter,
} from "@msheet/workbook";
import { describe, expect, it, vi } from "vitest";
import { SpreadsheetSession } from "../SpreadsheetSession";
import {
  createDeleteCellsHarness,
  DELETE_CELLS_CASES,
  expectDeleteCellsSuccess,
} from "./helpers/delete-cells-invariants";

describe("Delete Cells Shift Up/Left fixed invariants", () => {
  it("reports delete options unavailable when planning fails without publishing", () => {
    const save = vi.fn();
    const engine = new SpreadsheetEngine({
      persistence: { load: () => null, save },
      rows: 8,
      cols: 8,
    });
    const session = new SpreadsheetSession(engine);
    session.selection.setActiveCell({ row: 2, col: 2 });
    const before = engine.createDocumentSnapshot();
    const revision = engine.getRuntimeRevision();
    vi.spyOn(engine, "canDeleteCells").mockReturnValue(false);

    const readModel = session.structural.getCellShiftReadModel();

    expect(readModel.deleteEnabled).toBe(false);
    expect(readModel.deleteOptions.every((option) => !option.enabled)).toBe(true);
    expect(engine.createDocumentSnapshot()).toEqual(before);
    expect(engine.getRuntimeRevision()).toBe(revision);
    expect(save).not.toHaveBeenCalled();
  });

  it.each(DELETE_CELLS_CASES)(
    "shift $shift moves the complete rich lane and rewrites every durable owner",
    ({ shift }) => {
      const harness = createDeleteCellsHarness(shift);

      expect(harness.engine.canDeleteCells(
        harness.sheetId,
        harness.session.getState().selection.ranges[0]!,
        shift,
      )).toBe(true);
      expect(harness.session.structural.deleteCells(shift)).toBe(true);

      expectDeleteCellsSuccess(harness);
    },
  );

  it.each(DELETE_CELLS_CASES)(
    "shift $shift publishes and persists once with exact undo/redo and clipboard isolation",
    ({ shift }) => {
      const harness = createDeleteCellsHarness(shift);
      const documentBefore = harness.engine.createDocumentSnapshot();
      const revisionBefore = harness.engine.getRuntimeRevision();
      const selectionBefore = structuredClone(harness.session.getState().selection);
      const clipboardBefore = harness.session.clipboard.getPayload();
      const listener = vi.fn();
      const unsubscribe = harness.engine.subscribe(listener);
      expect(harness.session.clipboard.getOverlayModel()).toEqual({
        hasClipboard: true,
        mode: "copy",
        visible: true,
      });
      expect(documentBefore).toEqual(harness.baselineDocument);
      expect(harness.session.getState()).toMatchObject({
        historyHeadVersion: 0,
        undoStack: [],
        redoStack: [],
      });

      expect(harness.session.structural.deleteCells(shift)).toBe(true);

      expectDeleteCellsSuccess(harness);
      expect(harness.engine.getRuntimeRevision()).toBe(revisionBefore + 1);
      expect(listener).toHaveBeenCalledTimes(1);
      expect(harness.getSaveCount()).toBe(1);
      expect(harness.session.getState().selection).toEqual(selectionBefore);
      expect(harness.session.clipboard.getPayload()).toEqual(clipboardBefore);
      expect(harness.session.clipboard.getOverlayModel()).toEqual({
        hasClipboard: true,
        mode: "copy",
        visible: false,
      });
      expect(harness.session.getState()).toMatchObject({
        historyHeadVersion: 1,
        undoStack: [expect.objectContaining({ kind: "snapshot" })],
        redoStack: [],
      });
      const documentAfter = harness.engine.createDocumentSnapshot();
      const historyEntry = harness.session.getState().undoStack[0]!;

      harness.session.undo();
      expect(harness.engine.createDocumentSnapshot()).toEqual(documentBefore);
      expect(harness.session.getState()).toMatchObject({
        historyHeadVersion: 2,
        undoStack: [],
        redoStack: [historyEntry],
      });
      expect(harness.session.clipboard.getPayload()).toEqual(clipboardBefore);

      harness.session.redo();
      expect(harness.engine.createDocumentSnapshot()).toEqual(documentAfter);
      expect(harness.session.getState()).toMatchObject({
        historyHeadVersion: 3,
        undoStack: [historyEntry],
        redoStack: [],
      });
      expectDeleteCellsSuccess(harness);
      expect(harness.session.clipboard.getPayload()).toEqual(clipboardBefore);
      unsubscribe();
    },
  );

  it.each(DELETE_CELLS_CASES)(
    "shift $shift restores table-reference invalidations through undo and redo",
    ({ shift }) => {
      const engine = new SpreadsheetEngine({ cols: 6, persistence: null, rows: 6 });
      const sheetId = engine.getState().sheetOrder[0]!;
      const auditSheetId = engine.addSheet();
      expect(engine.setCellInput(sheetId, 1, 1, "H")).toEqual({ ok: true });
      expect(engine.setCellInput(sheetId, 2, 1, "1")).toEqual({ ok: true });
      const table = engine.createTableFromRange(sheetId, {
        topLeft: { row: 1, col: 1 },
        bottomRight: { row: 2, col: 1 },
      }, { name: "T" });
      expect(table).not.toBeNull();
      expect(engine.setCellInput(auditSheetId, 0, 0, "=T[H]"))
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
      const validationId = engine.addCustomFormulaDataValidationRule(auditSheetId, {
        ranges: [{ start: { row: 2, col: 0 }, end: { row: 2, col: 0 } }],
        formula: "=T[H]>0",
      });
      expect(conditionalFormatId).not.toBeNull();
      expect(validationId).not.toBeNull();

      const session = new SpreadsheetSession(engine);
      session.selection.setRange({ row: 1, col: 1 }, { row: 2, col: 1 });
      const before = engine.createDocumentSnapshot();

      expect(session.structural.deleteCells(shift)).toBe(true);
      expect(engine.getTable(table!.id)).toBeUndefined();
      expect(engine.getCellData(auditSheetId, 0, 0)?.input).toBe("=#REF!");
      expect(engine.getNamedRange("TableFormulaOwner")?.refersTo).toBe("=#REF!");
      expect(engine.getSheet(auditSheetId)?.conditionalFormats?.find(
        (rule) => rule.id === conditionalFormatId,
      )?.condition).toEqual({ type: "formula", formula: "=#REF!>0" });
      expect(engine.getDataValidationRules(auditSheetId).find(
        (rule) => rule.id === validationId,
      )?.condition).toMatchObject({ kind: "customFormula", formula: "=#REF!>0" });
      const after = engine.createDocumentSnapshot();

      session.undo();
      expect(engine.createDocumentSnapshot()).toEqual(before);
      expect(engine.canDeleteCells(
        sheetId,
        { start: { row: 1, col: 1 }, end: { row: 2, col: 1 } },
        shift,
      )).toBe(true);
      session.redo();
      expect(engine.createDocumentSnapshot()).toEqual(after);
      expect(engine.getTable(table!.id)).toBeUndefined();
      expect(engine.getCellData(auditSheetId, 0, 0)?.input).toBe("=#REF!");
      expect(engine.canDeleteCells(
        sheetId,
        { start: { row: 1, col: 1 }, end: { row: 2, col: 1 } },
        shift,
      )).toBe(true);
    },
  );

  it.each(["conditional-format", "data-validation"] as const)(
    "preserves Session state and history when a single-range multi-table %s formula rejects deletion",
    (ownerKind) => {
      const save = vi.fn();
      const engine = new SpreadsheetEngine({
        cols: 10,
        persistence: { load: () => null, save },
        rows: 6,
      });
      const sheetId = engine.getState().sheetOrder[0]!;
      ["First", "Removed", "Last"].forEach((input, index) => {
        expect(engine.setCellInput(sheetId, 1, index + 1, input)).toEqual({ ok: true });
        expect(engine.setCellInput(sheetId, 1, index + 5, input)).toEqual({ ok: true });
      });
      expect(engine.createTableFromRange(sheetId, {
        topLeft: { row: 1, col: 1 },
        bottomRight: { row: 2, col: 3 },
      }, { name: "T" })).not.toBeNull();
      expect(engine.createTableFromRange(sheetId, {
        topLeft: { row: 1, col: 5 },
        bottomRight: { row: 2, col: 7 },
      }, { name: "U" })).not.toBeNull();
      const ownerRange = {
        start: { row: 2, col: 1 },
        end: { row: 2, col: 7 },
      };
      if (ownerKind === "conditional-format") {
        expect(engine.addConditionalFormatRule(sheetId, {
          ranges: [ownerRange],
          condition: { type: "formula", formula: "=[@Removed]>0" },
          format: { bold: true },
        })).not.toBeNull();
      } else {
        expect(engine.addCustomFormulaDataValidationRule(sheetId, {
          ranges: [ownerRange],
          formula: "=[@Removed]>0",
        })).not.toBeNull();
      }

      const session = new SpreadsheetSession(engine);
      session.selection.setRange({ row: 1, col: 2 }, { row: 2, col: 2 });
      session.clipboard.copy();
      const before = captureDeleteSessionState(engine, session);
      const saveCount = save.mock.calls.length;
      const listener = vi.fn();
      engine.subscribe(listener);

      expect(engine.canDeleteCells(
        sheetId,
        session.getState().selection.ranges[0]!,
        "left",
      )).toBe(false);
      expect(session.structural.getCellShiftReadModel().deleteOptions.find(
        (option) => option.shift === "left",
      )?.enabled).toBe(false);
      expect(session.structural.deleteCells("left")).toBe(false);

      expectDeleteSessionState(engine, session, before);
      expect(save).toHaveBeenCalledTimes(saveCount);
      expect(listener).not.toHaveBeenCalled();
    },
  );

  it.each(["conditional-format", "data-validation"] as const)(
    "enables and histories a heterogeneous-table %s rewrite when every projected context agrees",
    (ownerKind) => {
      const engine = new SpreadsheetEngine({ cols: 10, persistence: null, rows: 6 });
      const sheetId = engine.getState().sheetOrder[0]!;
      ["First", "Removed", "Last"].forEach((input, index) => {
        expect(engine.setCellInput(sheetId, 1, index + 1, input)).toEqual({ ok: true });
      });
      ["First", "Other", "Last"].forEach((input, index) => {
        expect(engine.setCellInput(sheetId, 1, index + 5, input)).toEqual({ ok: true });
      });
      expect(engine.createTableFromRange(sheetId, {
        topLeft: { row: 1, col: 1 },
        bottomRight: { row: 2, col: 3 },
      }, { name: "T" })).not.toBeNull();
      expect(engine.createTableFromRange(sheetId, {
        topLeft: { row: 1, col: 5 },
        bottomRight: { row: 2, col: 7 },
      }, { name: "U" })).not.toBeNull();
      const ownerRange = {
        start: { row: 2, col: 1 },
        end: { row: 2, col: 7 },
      };
      const ruleId = ownerKind === "conditional-format"
        ? engine.addConditionalFormatRule(sheetId, {
            ranges: [ownerRange],
            condition: { type: "formula", formula: "=[@Removed]>0" },
            format: { bold: true },
          })
        : engine.addCustomFormulaDataValidationRule(sheetId, {
            ranges: [ownerRange],
            formula: "=[@Removed]>0",
          });
      expect(ruleId).not.toBeNull();
      expect(engine.setCellInput(sheetId, 0, 0, "clipboard sentinel"))
        .toEqual({ ok: true });

      const session = new SpreadsheetSession(engine);
      session.selection.setActiveCell({ row: 0, col: 0 });
      session.clipboard.copy();
      session.selection.setRange({ row: 1, col: 2 }, { row: 2, col: 2 });
      const documentBefore = engine.createDocumentSnapshot();
      const clipboardBefore = session.clipboard.getPayload();

      expect(engine.canDeleteCells(
        sheetId,
        session.getState().selection.ranges[0]!,
        "left",
      )).toBe(true);
      expect(session.structural.getCellShiftReadModel().deleteOptions.find(
        (option) => option.shift === "left",
      )?.enabled).toBe(true);
      expect(session.structural.deleteCells("left")).toBe(true);

      if (ownerKind === "conditional-format") {
        expect(engine.getSheet(sheetId)?.conditionalFormats?.find(
          (rule) => rule.id === ruleId,
        )?.condition).toEqual({ type: "formula", formula: "=#REF!>0" });
      } else {
        expect(engine.getDataValidationRules(sheetId).find(
          (rule) => rule.id === ruleId,
        )?.condition).toMatchObject({ kind: "customFormula", formula: "=#REF!>0" });
      }
      expect(session.getState()).toMatchObject({
        historyHeadVersion: 1,
        undoStack: [expect.objectContaining({ kind: "snapshot" })],
        redoStack: [],
      });
      expect(session.clipboard.getPayload()).toEqual(clipboardBefore);
      expect(session.clipboard.getOverlayModel()).toEqual({
        hasClipboard: true,
        mode: "copy",
        visible: false,
      });
      const documentAfter = engine.createDocumentSnapshot();

      session.undo();
      expect(engine.createDocumentSnapshot()).toEqual(documentBefore);
      expect(session.clipboard.getPayload()).toEqual(clipboardBefore);
      session.redo();
      expect(engine.createDocumentSnapshot()).toEqual(documentAfter);
      expect(session.clipboard.getPayload()).toEqual(clipboardBefore);
    },
  );

  it.each(["conditional-format", "data-validation"] as const)(
    "histories duplicate-ID %s owners without cross-applying their dispositions",
    (ownerKind) => {
      const engine = new SpreadsheetEngine({ cols: 8, persistence: null, rows: 6 });
      const sheetId = engine.getState().sheetOrder[0]!;
      ["First", "Removed", "Last"].forEach((input, index) => {
        expect(engine.setCellInput(sheetId, 1, index + 1, input)).toEqual({ ok: true });
      });
      expect(engine.createTableFromRange(sheetId, {
        topLeft: { row: 1, col: 1 },
        bottomRight: { row: 2, col: 3 },
      }, { name: "T" })).not.toBeNull();
      const sourceFormulas = ["=1", "=T[Removed]>0"];
      for (let formulaIndex = 0; formulaIndex < sourceFormulas.length; formulaIndex += 1) {
        const formula = sourceFormulas[formulaIndex]!;
        const ruleId = ownerKind === "conditional-format"
          ? engine.addConditionalFormatRule(sheetId, {
              ranges: [{
                start: { row: 0, col: formulaIndex },
                end: { row: 0, col: formulaIndex },
              }],
              condition: { type: "formula", formula },
              format: { bold: true },
            })
          : engine.addCustomFormulaDataValidationRule(sheetId, {
              ranges: [{
                start: { row: 0, col: formulaIndex },
                end: { row: 0, col: formulaIndex },
              }],
              formula,
            });
        expect(ruleId).not.toBeNull();
      }
      const mutableState = engine.createDocumentSnapshot();
      const rules = ownerKind === "conditional-format"
        ? mutableState.sheets[sheetId]!.conditionalFormats!
        : mutableState.sheets[sheetId]!.dataValidationRules!;
      rules.sort((left, right) => {
        const getFormula = (rule: typeof left): string => (
          "type" in rule.condition
            ? rule.condition.type === "formula" ? rule.condition.formula : ""
            : rule.condition.kind === "customFormula" ? rule.condition.formula : ""
        );
        return sourceFormulas.indexOf(getFormula(left))
          - sourceFormulas.indexOf(getFormula(right));
      });
      rules.forEach((rule) => {
        rule.id = "duplicate-rule-id";
      });
      if (ownerKind === "conditional-format") {
        mutableState.sheets[sheetId]!.conditionalFormats!.forEach((rule, index) => {
          rule.priority = index;
        });
      }
      engine.replaceDocument(mutableState);
      const session = new SpreadsheetSession(engine);
      session.selection.setRange({ row: 1, col: 2 }, { row: 2, col: 2 });
      const documentBefore = engine.createDocumentSnapshot();

      expect(session.structural.deleteCells("left")).toBe(true);

      const formulasAfter = ownerKind === "conditional-format"
        ? engine.getSheet(sheetId)!.conditionalFormats!.map((rule) => (
            rule.condition.type === "formula" ? rule.condition.formula : "unexpected"
          ))
        : engine.getDataValidationRules(sheetId).map((rule) => (
            rule.condition.kind === "customFormula" ? rule.condition.formula : "unexpected"
          ));
      expect(formulasAfter).toEqual(["=1", "=#REF!>0"]);
      expect(session.getState()).toMatchObject({
        historyHeadVersion: 1,
        undoStack: [expect.objectContaining({ kind: "snapshot" })],
        redoStack: [],
      });
      const documentAfter = engine.createDocumentSnapshot();

      session.undo();
      expect(engine.createDocumentSnapshot()).toEqual(documentBefore);
      session.redo();
      expect(engine.createDocumentSnapshot()).toEqual(documentAfter);
      const restoredIds = ownerKind === "conditional-format"
        ? engine.getSheet(sheetId)!.conditionalFormats!.map((rule) => rule.id)
        : engine.getDataValidationRules(sheetId).map((rule) => rule.id);
      expect(restoredIds).toEqual(["duplicate-rule-id", "duplicate-rule-id"]);
    },
  );

  it.each(["custom", "numeric"] as const)(
    "histories %s data-validation anchor translation with structured-reference invalidation",
    (conditionKind) => {
      const engine = new SpreadsheetEngine({ cols: 8, persistence: null, rows: 8 });
      const sheetId = engine.getState().sheetOrder[0]!;
      ["First", "Removed", "Last"].forEach((input, index) => {
        expect(engine.setCellInput(sheetId, 1, index + 1, input)).toEqual({ ok: true });
      });
      expect(engine.createTableFromRange(sheetId, {
        topLeft: { row: 1, col: 1 },
        bottomRight: { row: 2, col: 3 },
      }, { name: "T" })).not.toBeNull();
      const ownerRange = {
        start: { row: 2, col: 2 },
        end: { row: 2, col: 3 },
      };
      const ruleId = conditionKind === "custom"
        ? engine.addCustomFormulaDataValidationRule(sheetId, {
            ranges: [ownerRange],
            formula: "=[@Removed]+A1",
            formulaAnchor: { row: 2, col: 2 },
          })
        : engine.addNumericDataValidationRule(sheetId, {
            ranges: [ownerRange],
            mode: "wholeNumber",
            operator: "between",
            operand: { kind: "formula", formula: "=[@Removed]+A1" },
            operand2: { kind: "formula", formula: "=[@Removed]+B1" },
            formulaAnchor: { row: 2, col: 2 },
          });
      expect(ruleId).not.toBeNull();
      const session = new SpreadsheetSession(engine);
      session.selection.setRange({ row: 1, col: 2 }, { row: 2, col: 2 });
      const documentBefore = engine.createDocumentSnapshot();

      expect(session.structural.deleteCells("left")).toBe(true);

      const assertRewrittenRule = (): void => {
        const rule = engine.getDataValidationRules(sheetId).find(
          (candidate) => candidate.id === ruleId,
        );
        expect(rule).toMatchObject({
          ranges: [{ start: { row: 2, col: 2 }, end: { row: 2, col: 2 } }],
        });
        if (conditionKind === "custom") {
          expect(rule?.condition).toEqual({
            kind: "customFormula",
            formula: "=#REF!+B1",
            formulaAnchor: { row: 2, col: 2 },
          });
        } else {
          expect(rule?.condition).toEqual({
            kind: "number",
            mode: "wholeNumber",
            operator: "between",
            operand: { kind: "formula", formula: "=#REF!+B1" },
            operand2: { kind: "formula", formula: "=#REF!+C1" },
            formulaAnchor: { row: 2, col: 2 },
          });
        }
      };
      assertRewrittenRule();
      expect(session.getState()).toMatchObject({
        historyHeadVersion: 1,
        undoStack: [expect.objectContaining({ kind: "snapshot" })],
        redoStack: [],
      });
      const documentAfter = engine.createDocumentSnapshot();

      session.undo();
      expect(engine.createDocumentSnapshot()).toEqual(documentBefore);
      session.redo();
      expect(engine.createDocumentSnapshot()).toEqual(documentAfter);
      assertRewrittenRule();
    },
  );

  it.each(DELETE_CELLS_CASES)(
    "shift $shift restores table-chart detachment through undo and redo",
    ({ shift }) => {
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
      expect(chart).not.toBeNull();
      const session = new SpreadsheetSession(engine);
      session.selection.setRange({ row: 1, col: 1 }, { row: 2, col: 2 });
      const before = engine.createDocumentSnapshot();

      expect(session.structural.deleteCells(shift)).toBe(true);
      expect(engine.getTable(table!.id)).toBeUndefined();
      expect(engine.getSheetObject(chart!.id)?.chart?.source).toBeUndefined();
      const after = engine.createDocumentSnapshot();

      session.undo();
      expect(engine.createDocumentSnapshot()).toEqual(before);
      expect(engine.getSheetObject(chart!.id)?.chart?.source).toMatchObject({
        kind: "table",
        tableId: table!.id,
      });
      session.redo();
      expect(engine.createDocumentSnapshot()).toEqual(after);
      expect(engine.getSheetObject(chart!.id)?.chart?.source).toBeUndefined();
    },
  );

  it.each([
    {
      shift: "up" as const,
      merge: { topLeft: { row: 1, col: 1 }, bottomRight: { row: 2, col: 1 } },
    },
    {
      shift: "left" as const,
      merge: { topLeft: { row: 1, col: 1 }, bottomRight: { row: 1, col: 2 } },
    },
  ])("shift $shift restores a collapsed merge through undo and redo", ({ shift, merge }) => {
    const engine = new SpreadsheetEngine({ cols: 8, persistence: null, rows: 8 });
    const sheetId = engine.getState().sheetOrder[0]!;
    expect(engine.mergeRange(sheetId, merge)).toEqual({ ok: true, changed: true });
    const session = new SpreadsheetSession(engine);
    session.selection.setActiveCell({ row: 1, col: 1 });
    const before = engine.createDocumentSnapshot();

    expect(session.structural.deleteCells(shift)).toBe(true);
    expect(engine.getSheet(sheetId)?.merges).toEqual({});
    const after = engine.createDocumentSnapshot();

    session.undo();
    expect(engine.createDocumentSnapshot()).toEqual(before);
    session.redo();
    expect(engine.createDocumentSnapshot()).toEqual(after);
    expect(engine.getSheet(sheetId)?.merges).toEqual({});
  });

  it.each(DELETE_CELLS_CASES)(
    "shift $shift crosses the structured atomic Workbook boundary, not legacy deleteCells",
    ({ shift }) => {
      const harness = createDeleteCellsHarness(shift);
      const structuredDelete = vi.spyOn(harness.engine, "deleteRangeCells");
      const legacyDelete = vi.spyOn(harness.engine, "deleteCells");

      expect(harness.session.structural.deleteCells(shift)).toBe(true);

      expect(structuredDelete).toHaveBeenCalledOnce();
      expect(structuredDelete).toHaveBeenCalledWith({
        sheetId: harness.sheetId,
        range: harness.finalRange,
        shift,
      });
      expect(legacyDelete).not.toHaveBeenCalled();
    },
  );

  it.each(DELETE_CELLS_CASES)(
    "shift $shift preserves exact Session state when persistence rejects",
    ({ shift }) => {
      const harness = createDeleteCellsHarness(shift);
      const before = captureDeleteSessionState(harness.engine, harness.session);
      const listener = vi.fn();
      harness.engine.subscribe(listener);
      harness.setSaveFailure(new Error("delete cells persistence failure"));

      expect(() => harness.session.structural.deleteCells(shift))
        .toThrow("delete cells persistence failure");

      expect(harness.getSaveCount()).toBe(1);
      expect(listener).not.toHaveBeenCalled();
      expectDeleteSessionState(harness.engine, harness.session, before);
    },
  );

  it.each(DELETE_CELLS_CASES)(
    "shift $shift finalizes one Session history entry when a listener throws",
    ({ shift }) => {
      let saves = 0;
      const onListenerError = vi.fn();
      const persistence: PersistenceAdapter = {
        load: () => null,
        save: () => { saves += 1; },
      };
      const engine = new SpreadsheetEngine({
        cols: 8,
        onListenerError,
        persistence,
        rows: 8,
      });
      const sheetId = engine.getState().sheetOrder[0]!;
      const source = shift === "up" ? { row: 3, col: 2 } : { row: 2, col: 3 };
      expect(engine.setCellInput(sheetId, source.row, source.col, "shifted"))
        .toEqual({ ok: true });
      const session = new SpreadsheetSession(engine);
      session.selection.setActiveCell(source);
      session.clipboard.copy();
      session.selection.setActiveCell({ row: 2, col: 2 });
      const revisionBefore = engine.getRuntimeRevision();
      saves = 0;
      const throwingListener = vi.fn(() => { throw new Error("listener failed"); });
      const laterListener = vi.fn();
      engine.subscribe(throwingListener);
      engine.subscribe(laterListener);

      expect(session.structural.deleteCells(shift)).toBe(true);

      expect(engine.getCellData(sheetId, 2, 2)?.input).toBe("shifted");
      expect(engine.getRuntimeRevision()).toBe(revisionBefore + 1);
      expect(saves).toBe(1);
      expect(throwingListener).toHaveBeenCalledOnce();
      expect(laterListener).toHaveBeenCalledOnce();
      expect(onListenerError).toHaveBeenCalledWith(new Error("listener failed"));
      expect(session.getState()).toMatchObject({
        historyHeadVersion: 1,
        undoStack: [expect.objectContaining({ kind: "snapshot" })],
        redoStack: [],
      });
      expect(session.clipboard.getOverlayModel()).toEqual({
        hasClipboard: true,
        mode: "copy",
        visible: false,
      });
    },
  );

  it.each(["diagonal", null] as const)(
    "rejects malformed direct delete shift %s without touching Session or Workbook state",
    (shift) => {
      const engine = new SpreadsheetEngine({ cols: 6, persistence: null, rows: 6 });
      const sheetId = engine.getState().sheetOrder[0]!;
      expect(engine.setCellInput(sheetId, 2, 2, "sentinel")).toEqual({ ok: true });
      const session = new SpreadsheetSession(engine);
      session.selection.setActiveCell({ row: 2, col: 2 });
      session.clipboard.copy();
      const before = captureDeleteSessionState(engine, session);

      expect(session.structural.deleteCells(
        shift as unknown as Parameters<typeof session.structural.deleteCells>[0],
      )).toBe(false);

      expectDeleteSessionState(engine, session, before);
    },
  );

  it("rejects a hostile dispatch envelope without invoking Workbook", () => {
    const engine = new SpreadsheetEngine({ cols: 6, persistence: null, rows: 6 });
    const session = new SpreadsheetSession(engine);
    const structuredDelete = vi.spyOn(engine, "deleteRangeCells");
    const { proxy, revoke } = Proxy.revocable({ kind: "deleteCells", shift: "up" }, {});
    revoke();

    expect(session.structural.dispatch(proxy)).toBe(false);
    expect(structuredDelete).not.toHaveBeenCalled();
  });

  it.each(["changes", "throws"] as const)(
    "executes the validated descriptor snapshot when kind %s after validation",
    (postValidationBehavior) => {
      const save = vi.fn();
      const engine = new SpreadsheetEngine({
        cols: 6,
        persistence: { load: () => null, save },
        rows: 6,
      });
      const sheetId = engine.getState().sheetOrder[0]!;
      expect(engine.setCellInput(sheetId, 0, 0, "clipboard sentinel"))
        .toEqual({ ok: true });
      expect(engine.setCellInput(sheetId, 1, 1, "remove"))
        .toEqual({ ok: true });
      expect(engine.setCellInput(sheetId, 2, 1, "shifted"))
        .toEqual({ ok: true });
      expect(engine.setCellInput(sheetId, 1, 3, "row sentinel"))
        .toEqual({ ok: true });
      expect(engine.setCellInput(sheetId, 2, 3, "wrong row source"))
        .toEqual({ ok: true });
      const session = new SpreadsheetSession(engine);
      session.selection.setActiveCell({ row: 0, col: 0 });
      session.clipboard.copy();
      session.selection.setActiveCell({ row: 1, col: 1 });
      const before = captureDeleteSessionState(engine, session);
      const expectedEngine = new SpreadsheetEngine({ cols: 6, persistence: null, rows: 6 });
      expectedEngine.replaceDocument(before.document);
      expect(expectedEngine.deleteRangeCells({
        sheetId,
        range: before.selection.ranges[0]!,
        shift: "up",
      })).toEqual({ ok: true, changed: true });
      const expectedDocument = expectedEngine.createDocumentSnapshot();
      save.mockClear();
      const workbookListener = vi.fn();
      const unsubscribe = engine.subscribe(workbookListener);
      let afterValidation = false;
      let kindReads = 0;
      let shiftReads = 0;
      const command = {
        get kind(): string {
          kindReads += 1;
          if (!afterValidation) return "deleteCells";
          if (postValidationBehavior === "throws") {
            throw new Error("kind was read after validation");
          }
          return "deleteRows";
        },
        get shift(): string {
          shiftReads += 1;
          afterValidation = true;
          return "up";
        },
      };

      expect(session.structural.dispatch(command)).toBe(true);

      unsubscribe();
      expect(kindReads).toBe(1);
      expect(shiftReads).toBe(1);
      expect(engine.createDocumentSnapshot()).toEqual(expectedDocument);
      expect(engine.getRuntimeRevision()).toBe(before.revision + 1);
      expect(save).toHaveBeenCalledOnce();
      expect(workbookListener).toHaveBeenCalledOnce();
      expect(engine.getCellData(sheetId, 1, 1)?.input).toBe("shifted");
      expect(engine.getCellData(sheetId, 1, 3)?.input).toBe("row sentinel");
      expect(session.getState()).toMatchObject({
        historyHeadVersion: before.historyHeadVersion + 1,
        redoStack: before.redoStack,
        selection: before.selection,
        undoStack: [
          ...before.undoStack,
          {
            kind: "snapshot",
            before: before.document,
            after: expectedDocument,
          },
        ],
      });
      expect(session.clipboard.getPayload()).toEqual(before.clipboardPayload);
      expect(session.clipboard.getOverlayModel()).toEqual({
        hasClipboard: true,
        mode: "copy",
        visible: false,
      });
    },
  );
});

interface DeleteSessionStateSnapshot {
  clipboardOverlay: ReturnType<SpreadsheetSession["clipboard"]["getOverlayModel"]>;
  clipboardPayload: ReturnType<SpreadsheetSession["clipboard"]["getPayload"]>;
  document: ReturnType<SpreadsheetEngine["createDocumentSnapshot"]>;
  historyHeadVersion: number;
  redoStack: SpreadsheetSession["getState"] extends () => infer TState
    ? TState extends { redoStack: infer TRedoStack } ? TRedoStack : never
    : never;
  revision: number;
  selection: ReturnType<SpreadsheetSession["getState"]>["selection"];
  undoStack: SpreadsheetSession["getState"] extends () => infer TState
    ? TState extends { undoStack: infer TUndoStack } ? TUndoStack : never
    : never;
}

function captureDeleteSessionState(
  engine: SpreadsheetEngine,
  session: SpreadsheetSession,
): DeleteSessionStateSnapshot {
  const state = session.getState();
  return {
    clipboardOverlay: session.clipboard.getOverlayModel(),
    clipboardPayload: session.clipboard.getPayload(),
    document: engine.createDocumentSnapshot(),
    historyHeadVersion: state.historyHeadVersion,
    redoStack: [...state.redoStack],
    revision: engine.getRuntimeRevision(),
    selection: structuredClone(state.selection),
    undoStack: [...state.undoStack],
  };
}

function expectDeleteSessionState(
  engine: SpreadsheetEngine,
  session: SpreadsheetSession,
  expected: DeleteSessionStateSnapshot,
): void {
  expect.soft(engine.createDocumentSnapshot()).toEqual(expected.document);
  expect.soft(engine.getRuntimeRevision()).toBe(expected.revision);
  expect.soft(session.getState()).toMatchObject({
    historyHeadVersion: expected.historyHeadVersion,
    redoStack: expected.redoStack,
    selection: expected.selection,
    undoStack: expected.undoStack,
  });
  expect.soft(session.clipboard.getPayload()).toEqual(expected.clipboardPayload);
  expect.soft(session.clipboard.getOverlayModel()).toEqual(expected.clipboardOverlay);
}
