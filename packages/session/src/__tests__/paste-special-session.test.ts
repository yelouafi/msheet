import { describe, expect, it } from "vitest";
import {
  SpreadsheetEngine,
  type PersistenceAdapter,
  type PersistedState,
} from "@msheet/workbook";
import { SpreadsheetSession } from "../SpreadsheetSession";
import { unwrapCellValue } from "./helpers/cell-values";
import { getCellBorderStyle } from "@msheet/core/borders";

function createHarness(persistence: PersistenceAdapter | null = null) {
  const engine = new SpreadsheetEngine({ persistence, rows: 12, cols: 12 });
  const session = new SpreadsheetSession(engine);
  const sheetId = session.getState().activeSheetId;
  return { engine, session, sheetId };
}

function valueAt(engine: SpreadsheetEngine, sheetId: string, row: number, col: number) {
  return unwrapCellValue(engine.getCellData(sheetId, row, col)?.value ?? null);
}

describe("SpreadsheetSession paste special", () => {
  it("owns dialog availability, option normalization, and range labels", () => {
    const { engine, session, sheetId } = createHarness();

    expect(session.clipboard.getPasteSpecialDialogReadModel()).toMatchObject({
      enabled: false,
      sourceRangeLabel: "",
      targetRangeLabel: "A1",
    });

    engine.setCellInput(sheetId, 0, 0, "1");
    engine.setCellInput(sheetId, 1, 0, "2");
    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 0 });
    session.clipboard.copy();
    session.selection.setActiveCell({ row: 3, col: 3 });

    const readModel = session.clipboard.getPasteSpecialDialogReadModel({
      mode: "formula",
      operation: "add",
      skipBlanks: true,
      transpose: true,
    });
    expect(readModel).toMatchObject({
      enabled: true,
      operationEnabled: true,
      options: {
        mode: "formula",
        operation: "add",
        skipBlanks: true,
        transpose: true,
      },
      sourceRangeLabel: "A1:A2",
      targetRangeLabel: "D4:E4",
    });
    expect(readModel.command).toEqual({ kind: "pasteSpecial", options: readModel.options });

    session.editor.startEditing("2");
    const editingReadModel = session.clipboard.getPasteSpecialDialogReadModel();
    expect(editingReadModel.enabled).toBe(false);
    expect(editingReadModel.pasteTypeOptions.every((option) => !option.enabled)).toBe(true);
  });

  it("reports the entire compatible tiled target selection", () => {
    const { engine, session, sheetId } = createHarness();
    engine.setCellInput(sheetId, 0, 0, "1");
    engine.setCellInput(sheetId, 1, 0, "2");
    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 0 });
    session.clipboard.copy();

    session.selection.setRange({ row: 3, col: 3 }, { row: 6, col: 4 });

    expect(session.clipboard.getPasteSpecialDialogReadModel()).toMatchObject({
      sourceRangeLabel: "A1:A2",
      targetRangeLabel: "D4:E7",
    });
  });

  it("transposes formulas, skips blanks, and records one undo/redo operation", () => {
    const { engine, session, sheetId } = createHarness();
    engine.setCellInput(sheetId, 0, 0, "1");
    engine.setCellInput(sheetId, 0, 1, "2");
    engine.setCellInput(sheetId, 1, 0, "=A1+10");
    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 1 });
    session.clipboard.copy();

    engine.setCellInput(sheetId, 3, 4, "Previous");
    engine.setCellInput(sheetId, 4, 4, "Keep blank target");
    session.selection.setActiveCell({ row: 3, col: 3 });
    const undoCount = session.getState().undoStack.length;
    expect(session.clipboard.pasteSpecial({
      mode: "formula",
      operation: "none",
      skipBlanks: true,
      transpose: true,
    })).toEqual({ ok: true });

    expect(engine.getCellData(sheetId, 3, 3)?.input).toBe("1");
    expect(engine.getCellData(sheetId, 4, 3)?.input).toBe("2");
    expect(engine.getCellData(sheetId, 3, 4)?.input).toBe("=E3+10");
    expect(engine.getCellData(sheetId, 4, 4)?.input).toBe("Keep blank target");
    expect(session.getState().selection.ranges[0]).toEqual({
      start: { row: 3, col: 3 },
      end: { row: 4, col: 4 },
    });
    expect(session.getState().undoStack).toHaveLength(undoCount + 1);

    session.undo();
    expect(engine.getCellData(sheetId, 3, 3)).toBeUndefined();
    expect(engine.getCellData(sheetId, 3, 4)?.input).toBe("Previous");
    expect(engine.getCellData(sheetId, 4, 4)?.input).toBe("Keep blank target");

    session.redo();
    expect(engine.getCellData(sheetId, 3, 4)?.input).toBe("=E3+10");
    expect(engine.getCellData(sheetId, 4, 4)?.input).toBe("Keep blank target");
  });

  it.each([
    ["add", 12],
    ["subtract", 8],
    ["multiply", 20],
    ["divide", 5],
  ] as const)("applies the %s operation to durable cell values", (operation, expected) => {
    const { engine, session, sheetId } = createHarness();
    engine.setCellInput(sheetId, 0, 0, "2");
    session.selection.setActiveCell({ row: 0, col: 0 });
    session.clipboard.copy();
    engine.setCellInput(sheetId, 2, 2, "10");
    session.selection.setActiveCell({ row: 2, col: 2 });

    expect(session.clipboard.pasteSpecial({
      mode: "values",
      operation,
      skipBlanks: false,
      transpose: false,
    })).toEqual({ ok: true });
    expect(valueAt(engine, sheetId, 2, 2)).toBe(expected);
  });

  it("transposes formatting and validation-only coverage", () => {
    const { engine, session, sheetId } = createHarness();
    engine.setCellInput(sheetId, 0, 0, "A");
    engine.setCellInput(sheetId, 0, 1, "B");
    engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 1 }, end: { row: 0, col: 1 } }],
      source: { kind: "literal", values: ["B"] },
      invalidBehavior: "reject",
      allowBlank: false,
    });
    session.selection.setActiveCell({ row: 0, col: 1 });
    session.toolbar.formatSelectedCells({ bold: true, bgColor: "#ffee88" });
    session.toolbar.applyBorderPreset("top");
    expect(session.conditionalFormats.addRule(
      { type: "formula", formula: "=B1=\"B\"" },
      { textColor: "#123456" },
    )).toBe(true);
    session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 1 });
    session.clipboard.copy();

    session.selection.setActiveCell({ row: 3, col: 3 });
    expect(session.clipboard.pasteSpecial({
      mode: "formats",
      operation: "none",
      skipBlanks: false,
      transpose: true,
    })).toEqual({ ok: true });
    expect(engine.getCellData(sheetId, 3, 3)?.format?.bold).toBeUndefined();
    expect(engine.getCellData(sheetId, 4, 3)?.format).toMatchObject({
      bold: true,
      bgColor: "#ffee88",
    });
    expect(getCellBorderStyle(
      engine.getSheet(sheetId)?.borderEdges,
      4,
      3,
      "left",
    )).toMatchObject({ color: "#111827", width: 1 });
    expect(engine.getState().sheets[sheetId].conditionalFormats).toContainEqual(
      expect.objectContaining({
        ranges: [{ start: { row: 4, col: 3 }, end: { row: 4, col: 3 } }],
        condition: { type: "formula", formula: "=D5=\"B\"" },
      }),
    );

    session.selection.setActiveCell({ row: 6, col: 3 });
    expect(session.clipboard.pasteSpecial({
      mode: "validation",
      operation: "none",
      skipBlanks: false,
      transpose: true,
    })).toEqual({ ok: true });
    expect(engine.getDataValidationRule(sheetId, { row: 6, col: 3 })).toBeNull();
    expect(engine.getDataValidationRule(sheetId, { row: 7, col: 3 })?.condition).toMatchObject({
      kind: "list",
      source: { kind: "literal", values: ["B"] },
    });
  });

  it("reanchors conditional-format formulas after skip-blanks removes the original anchor", () => {
    const { engine, session, sheetId } = createHarness();
    engine.setCellInput(sheetId, 1, 0, "1");
    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 0 });
    expect(session.conditionalFormats.addRule(
      { type: "formula", formula: "=A1>0" },
      { bgColor: "#ffee88" },
    )).toBe(true);
    session.clipboard.copy();

    session.selection.setActiveCell({ row: 3, col: 2 });
    expect(session.clipboard.pasteSpecial({
      mode: "formats",
      operation: "none",
      skipBlanks: true,
      transpose: false,
    })).toEqual({ ok: true });

    expect(engine.getState().sheets[sheetId].conditionalFormats).toContainEqual(
      expect.objectContaining({
        ranges: [{ start: { row: 4, col: 2 }, end: { row: 4, col: 2 } }],
        condition: { type: "formula", formula: "=C5>0" },
      }),
    );
  });

  it("persists the result of a transposed special paste", () => {
    let persisted: PersistedState | null = null;
    const persistence: PersistenceAdapter = {
      load: () => persisted,
      save: (state) => {
        persisted = JSON.parse(JSON.stringify(state)) as PersistedState;
      },
    };
    const { engine, session, sheetId } = createHarness(persistence);
    engine.setCellInput(sheetId, 0, 0, "4");
    engine.setCellInput(sheetId, 1, 0, "5");
    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 0 });
    session.clipboard.copy();
    session.selection.setActiveCell({ row: 3, col: 3 });
    session.clipboard.pasteSpecial({
      mode: "values",
      operation: "none",
      skipBlanks: false,
      transpose: true,
    });

    const restored = new SpreadsheetEngine({ persistence, rows: 1, cols: 1 });
    expect(valueAt(restored, sheetId, 3, 3)).toBe(4);
    expect(valueAt(restored, sheetId, 3, 4)).toBe(5);
  });
});
