import { describe, expect, it } from "vitest";
import { getCellBorderStyle } from "@msheet/core/borders";
import {
  SpreadsheetEngine,
  type PersistenceAdapter,
  type PersistedState,
} from "@msheet/workbook";
import { SpreadsheetSession } from "../SpreadsheetSession";

function createHarness(persistence: PersistenceAdapter | null = null) {
  const engine = new SpreadsheetEngine({ persistence, rows: 16, cols: 12 });
  const session = new SpreadsheetSession(engine);
  const sheetId = session.getState().activeSheetId;
  return { engine, session, sheetId };
}

describe("SpreadsheetSession Format Painter", () => {
  it("captures only selection formatting in session-owned state", () => {
    const { engine, session, sheetId } = createHarness();
    engine.setCellInput(sheetId, 0, 2, "ordinary clipboard");
    session.selection.setActiveCell({ row: 0, col: 2 });
    session.clipboard.copy();
    const clipboardBefore = session.clipboard.getPayload();

    engine.setCellInput(sheetId, 0, 0, "Source value");
    engine.setCellInput(sheetId, 0, 1, "=1+1");
    session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 1 });
    session.toolbar.formatSelectedCells({
      bold: true,
      displayFormat: "#,##0.00",
    });

    expect(session.formatPainter.capture()).toBe(true);
    expect(session.formatPainter.getReadModel()).toMatchObject({
      active: true,
      enabled: true,
      sourceRangeLabel: "A1:B1",
    });
    expect(session.getState().formatPainter?.cells).toEqual({
      "0,0": {
        format: { bold: true, displayFormat: "#,##0.00" },
        input: "",
      },
      "0,1": {
        format: { bold: true, displayFormat: "#,##0.00" },
        input: "",
      },
    });
    expect(session.clipboard.getPayload()).toEqual(clipboardBefore);

    expect(session.formatPainter.cancel()).toBe(true);
    expect(session.formatPainter.getReadModel().active).toBe(false);
  });

  it("tiles formats, borders, and translated conditional formats as one undoable paint", () => {
    const { engine, session, sheetId } = createHarness();
    engine.setCellInput(sheetId, 0, 0, "Source A");
    engine.setCellInput(sheetId, 0, 1, "=A1&\" source\"");
    engine.setColumnWidths(sheetId, [{ col: 0, width: 180 }]);

    session.selection.setActiveCell({ row: 0, col: 0 });
    session.toolbar.formatSelectedCells({
      bold: true,
      displayFormat: "#,##0.00",
      textColor: "#123456",
    });
    session.selection.setActiveCell({ row: 0, col: 1 });
    session.toolbar.formatSelectedCells({ bgColor: "#ffee88", italic: true });
    session.toolbar.applyBorderPreset("top");
    expect(session.conditionalFormats.addRule(
      { type: "formula", formula: "=A1>0" },
      { textColor: "#aa0000" },
    )).toBe(true);
    engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 1 }, end: { row: 0, col: 1 } }],
      source: { kind: "literal", values: ["Source A"] },
      invalidBehavior: "reject",
      allowBlank: true,
    });

    session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 1 });
    expect(session.formatPainter.capture()).toBe(true);

    for (let row = 3; row <= 4; row += 1) {
      for (let col = 3; col <= 6; col += 1) {
        engine.setCellInput(sheetId, row, col, `Destination ${row},${col}`);
      }
    }
    engine.setCellInput(sheetId, 3, 4, "=D4&\" kept\"");
    engine.setColumnWidths(sheetId, [{ col: 3, width: 77 }]);
    engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 3, col: 4 }, end: { row: 3, col: 4 } }],
      source: { kind: "literal", values: ["kept"] },
      invalidBehavior: "warn",
      allowBlank: true,
    });

    session.selection.setRange({ row: 3, col: 3 }, { row: 4, col: 6 });
    const undoCount = session.getState().undoStack.length;
    expect(session.formatPainter.paint()).toEqual({ ok: true });

    expect(session.getState().formatPainter).toBeNull();
    expect(session.getState().undoStack).toHaveLength(undoCount + 1);
    expect(engine.getCellData(sheetId, 3, 3)).toMatchObject({
      input: "Destination 3,3",
      format: {
        bold: true,
        displayFormat: "#,##0.00",
        textColor: "#123456",
      },
    });
    expect(engine.getCellData(sheetId, 3, 4)).toMatchObject({
      input: "=D4&\" kept\"",
      format: { bgColor: "#ffee88", italic: true },
    });
    expect(engine.getCellData(sheetId, 4, 5)?.format).toMatchObject({
      bold: true,
      displayFormat: "#,##0.00",
    });
    expect(getCellBorderStyle(
      engine.getSheet(sheetId)?.borderEdges,
      4,
      6,
      "top",
    )).toMatchObject({ color: "#111827", width: 1 });
    expect(engine.getDataValidationRule(sheetId, { row: 3, col: 4 })?.condition)
      .toMatchObject({
        kind: "list",
        source: { kind: "literal", values: ["kept"] },
      });
    expect(engine.getSheet(sheetId)?.columnWidths[3]).toBe(77);
    expect(engine.hasMergeInRange(sheetId, {
      topLeft: { row: 3, col: 3 },
      bottomRight: { row: 4, col: 6 },
    })).toBe(false);

    const paintedRules = (engine.getSheet(sheetId)?.conditionalFormats ?? [])
      .filter((rule) => rule.ranges.some((range) => range.start.row >= 3));
    expect(paintedRules).toEqual(expect.arrayContaining([
      expect.objectContaining({
        ranges: [{ start: { row: 3, col: 4 }, end: { row: 3, col: 4 } }],
        condition: { type: "formula", formula: "=D4>0" },
      }),
      expect.objectContaining({
        ranges: [{ start: { row: 4, col: 6 }, end: { row: 4, col: 6 } }],
        condition: { type: "formula", formula: "=F5>0" },
      }),
    ]));

    session.undo();
    expect(engine.getCellData(sheetId, 3, 3)?.format?.bold).toBeUndefined();
    expect(engine.getCellData(sheetId, 3, 4)?.input).toBe("=D4&\" kept\"");
    expect(
      (engine.getSheet(sheetId)?.conditionalFormats ?? []).some(
        (rule) => rule.ranges.some((range) => range.start.row >= 3),
      ),
    ).toBe(false);

    session.redo();
    expect(engine.getCellData(sheetId, 4, 5)?.format?.bold).toBe(true);
    expect(
      (engine.getSheet(sheetId)?.conditionalFormats ?? []).some(
        (rule) => rule.condition.type === "formula"
          && rule.condition.formula === "=F5>0",
      ),
    ).toBe(true);
  });

  it("rebases formula-bearing conditional formats when the captured range is clipped", () => {
    const { engine, session, sheetId } = createHarness();
    engine.setCellInput(sheetId, 0, 0, "1");
    engine.setCellInput(sheetId, 0, 1, "2");
    session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 1 });
    expect(session.conditionalFormats.addRule(
      { type: "formula", formula: "=A1>0" },
      { bold: true },
    )).toBe(true);
    expect(session.conditionalFormats.addRule(
      {
        type: "cellValue",
        operator: "greaterThan",
        value: { kind: "formula", formula: "=A1+1" },
      },
      { italic: true },
    )).toBe(true);
    expect(session.conditionalFormats.addRule(
      {
        type: "colorScale",
        minColor: "#f8696b",
        min: { type: "formula", value: { kind: "formula", formula: "=A1" } },
        maxColor: "#63be7b",
        max: { type: "formula", value: { kind: "formula", formula: "=B1" } },
      },
      {},
    )).toBe(true);

    session.selection.setActiveCell({ row: 0, col: 1 });
    expect(session.formatPainter.capture()).toBe(true);

    const capturedRules = session.getState().formatPainter?.conditionalFormats ?? [];
    expect(capturedRules.find((rule) => rule.condition.type === "formula")?.condition)
      .toEqual({ type: "formula", formula: "=B1>0" });
    expect(capturedRules.find((rule) => rule.condition.type === "cellValue")?.condition)
      .toEqual({
        type: "cellValue",
        operator: "greaterThan",
        value: { kind: "formula", formula: "=B1+1" },
      });
    expect(capturedRules.find((rule) => rule.condition.type === "colorScale")?.condition)
      .toEqual({
        type: "colorScale",
        minColor: "#f8696b",
        min: { type: "formula", value: { kind: "formula", formula: "=B1" } },
        maxColor: "#63be7b",
        max: { type: "formula", value: { kind: "formula", formula: "=C1" } },
      });

    session.selection.setActiveCell({ row: 3, col: 3 });
    expect(session.formatPainter.paint()).toEqual({ ok: true });

    const paintedRules = (engine.getSheet(sheetId)?.conditionalFormats ?? [])
      .filter((rule) => rule.ranges.some((range) => range.start.row === 3));
    expect(paintedRules.find((rule) => rule.condition.type === "formula")?.condition)
      .toEqual({ type: "formula", formula: "=D4>0" });
    expect(paintedRules.find((rule) => rule.condition.type === "cellValue")?.condition)
      .toEqual({
        type: "cellValue",
        operator: "greaterThan",
        value: { kind: "formula", formula: "=D4+1" },
      });
    expect(paintedRules.find((rule) => rule.condition.type === "colorScale")?.condition)
      .toEqual({
        type: "colorScale",
        minColor: "#f8696b",
        min: { type: "formula", value: { kind: "formula", formula: "=D4" } },
        maxColor: "#63be7b",
        max: { type: "formula", value: { kind: "formula", formula: "=E4" } },
      });
  });

  it("paints formatting across merged destinations instead of consuming the painter", () => {
    const { engine, session, sheetId } = createHarness();
    engine.setCellInput(sheetId, 0, 0, "Source");
    session.selection.setActiveCell({ row: 0, col: 0 });
    session.toolbar.formatSelectedCells({
      bold: true,
      displayFormat: "#,##0.00",
    });
    session.toolbar.applyBorderPreset("outer");
    expect(session.formatPainter.capture()).toBe(true);

    expect(engine.mergeRange(sheetId, {
      topLeft: { row: 3, col: 3 },
      bottomRight: { row: 3, col: 4 },
    }).ok).toBe(true);
    session.selection.setRange({ row: 3, col: 3 }, { row: 3, col: 4 });

    const undoCount = session.getState().undoStack.length;
    expect(session.formatPainter.paint()).toEqual({ ok: true });
    expect(session.formatPainter.getReadModel().active).toBe(false);
    expect(session.getState().undoStack).toHaveLength(undoCount + 1);
    expect(engine.getCellData(sheetId, 3, 3)?.format).toMatchObject({
      bold: true,
      displayFormat: "#,##0.00",
    });
    expect(engine.getCellData(sheetId, 3, 4)?.format).toMatchObject({
      bold: true,
      displayFormat: "#,##0.00",
    });
    expect(getCellBorderStyle(
      engine.getSheet(sheetId)?.borderEdges,
      3,
      3,
      "top",
    )).toMatchObject({ color: "#111827", width: 1 });

    session.undo();
    expect(engine.getCellData(sheetId, 3, 3)?.format).toBeUndefined();
    expect(engine.getCellData(sheetId, 3, 4)?.format).toBeUndefined();
    expect(engine.hasMergeInRange(sheetId, {
      topLeft: { row: 3, col: 3 },
      bottomRight: { row: 3, col: 4 },
    })).toBe(true);
  });

  it("persists painted cell, border, number, and conditional formatting", () => {
    let persisted: PersistedState | null = null;
    const persistence: PersistenceAdapter = {
      load: () => persisted,
      save: (state) => {
        persisted = JSON.parse(JSON.stringify(state)) as PersistedState;
      },
    };
    const { engine, session, sheetId } = createHarness(persistence);
    engine.setCellInput(sheetId, 0, 0, "1");
    session.selection.setActiveCell({ row: 0, col: 0 });
    session.toolbar.formatSelectedCells({
      bgColor: "#abcdef",
      displayFormat: "0.0%",
    });
    session.toolbar.applyBorderPreset("outer");
    expect(session.conditionalFormats.addRule(
      { type: "formula", formula: "=A1>0" },
      { bold: true },
    )).toBe(true);
    expect(session.formatPainter.capture()).toBe(true);

    engine.setCellInput(sheetId, 5, 5, "Keep");
    session.selection.setActiveCell({ row: 5, col: 5 });
    expect(session.formatPainter.paint()).toEqual({ ok: true });

    const restored = new SpreadsheetEngine({ persistence, rows: 1, cols: 1 });
    expect(restored.getCellData(sheetId, 5, 5)).toMatchObject({
      input: "Keep",
      format: { bgColor: "#abcdef", displayFormat: "0.0%" },
    });
    expect(getCellBorderStyle(
      restored.getSheet(sheetId)?.borderEdges,
      5,
      5,
      "top",
    )).toMatchObject({ color: "#111827", width: 1 });
    expect(restored.getSheet(sheetId)?.conditionalFormats).toContainEqual(
      expect.objectContaining({
        ranges: [{ start: { row: 5, col: 5 }, end: { row: 5, col: 5 } }],
        condition: { type: "formula", formula: "=F6>0" },
      }),
    );
  });
});
