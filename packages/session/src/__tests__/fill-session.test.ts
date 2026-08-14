import { describe, expect, it } from "vitest";
import { createBorderEdgeKey, getCellBorderStyle } from "@msheet/core/borders";
import { SpreadsheetEngine } from "@msheet/workbook";
import { SpreadsheetSession } from "../SpreadsheetSession";
import { unwrapCellValue } from "./helpers/cell-values";

function setup() {
  const engine = new SpreadsheetEngine({ persistence: null, rows: 30, cols: 12 });
  const session = new SpreadsheetSession(engine);
  const sheetId = session.getState().activeSheetId;
  return { engine, session, sheetId };
}

function value(engine: SpreadsheetEngine, sheetId: string, row: number, col: number) {
  return unwrapCellValue(engine.getCellData(sheetId, row, col)?.value ?? null);
}

describe("SpreadsheetSession fill commands", () => {
  it("owns directional availability and preserves the selected range", () => {
    const { engine, session, sheetId } = setup();
    engine.setCellInput(sheetId, 0, 0, "Seed");
    session.selection.setRange({ row: 0, col: 0 }, { row: 2, col: 1 });

    expect(session.fill.getReadModel().directions).toEqual([
      expect.objectContaining({ direction: "down", enabled: true }),
      expect.objectContaining({ direction: "up", enabled: true }),
      expect.objectContaining({ direction: "left", enabled: true }),
      expect.objectContaining({ direction: "right", enabled: true }),
    ]);
    const selectionBefore = session.getState().selection;
    expect(session.fill.dispatch({ kind: "fillSelection", direction: "down" })).toBe(true);
    expect(value(engine, sheetId, 2, 0)).toBe("Seed");
    expect(session.getState().selection).toEqual(selectionBefore);
  });

  it("records one semantic history entry and restores the entire fill on undo/redo", () => {
    const { engine, session, sheetId } = setup();
    engine.setCellInput(sheetId, 0, 1, "10");
    engine.setCellInput(sheetId, 0, 0, "=10+$B$1");
    session.selection.setRange({ row: 0, col: 0 }, { row: 3, col: 0 });

    expect(session.fill.execute({ kind: "fillSelection", direction: "down" })).toBe(true);
    expect(session.getState().undoStack).toHaveLength(1);
    expect(engine.getCellData(sheetId, 3, 0)?.input).toBe("=10+$B$1");

    session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });
    expect(value(engine, sheetId, 1, 0)).toBeNull();
    expect(value(engine, sheetId, 3, 0)).toBeNull();
    session.toolbar.executeHistoryClipboardCommand({ kind: "redo" });
    expect(value(engine, sheetId, 1, 0)).toBe(20);
    expect(value(engine, sheetId, 3, 0)).toBe(20);
  });

  it("provides dialog defaults and executes one controlled series transaction", () => {
    const { engine, session, sheetId } = setup();
    engine.setCellInput(sheetId, 0, 0, "2026-08-14");
    session.selection.setRange({ row: 0, col: 0 }, { row: 4, col: 0 });

    expect(session.fill.getSeriesDialogReadModel()).toMatchObject({
      defaultDirection: "down",
      defaultSeriesType: "date",
      enabled: true,
      rangeLabel: "A1:A5",
      step: 1,
    });
    expect(session.fill.execute(session.fill.createSeriesCommand({
      direction: "down",
      seriesType: "weekday",
      step: 1,
      stopValue: "2026-08-18",
    }))).toBe(true);
    expect(value(engine, sheetId, 1, 0)).toBe(46251);
    expect(value(engine, sheetId, 2, 0)).toBe(46252);
    expect(value(engine, sheetId, 3, 0)).toBeNull();
    expect(session.getState().undoStack).toHaveLength(1);
  });

  it("disables fills for a one-cell or actively edited selection", () => {
    const { engine, session, sheetId } = setup();
    expect(session.fill.getReadModel().fillSeriesEnabled).toBe(false);
    expect(session.fill.execute({ kind: "fillSelection", direction: "down" })).toBe(false);

    session.selection.setRange({ row: 0, col: 0 }, { row: 2, col: 0 });
    session.editor.startEditing("draft");
    expect(session.fill.getReadModel().directions[0]?.enabled).toBe(false);
    session.editor.cancelEdit();

    expect(engine.mergeRange(sheetId, {
      topLeft: { row: 1, col: 0 },
      bottomRight: { row: 2, col: 0 },
    })).toMatchObject({ ok: true, changed: true });
    expect(session.fill.getReadModel().directions.every((option) => !option.enabled)).toBe(true);
    expect(session.fill.getReadModel().fillSeriesEnabled).toBe(false);
    expect(session.fill.execute({ kind: "fillSelection", direction: "down" })).toBe(false);
  });

  it("copies border-only formatting with one undo and redo operation", () => {
    const { engine, session, sheetId } = setup();
    engine.patchBorderEdges(sheetId, [{
      key: createBorderEdgeKey("horizontal", 0, 0),
      owner: "end",
      style: { color: "#ef4444", width: 3, lineStyle: "solid" },
    }, {
      key: createBorderEdgeKey("vertical", 1, 1),
      owner: "start",
      style: { color: "#2563eb", width: 1, lineStyle: "dashed" },
    }]);
    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 0 });

    expect(session.fill.execute({ kind: "fillSelection", direction: "down" })).toBe(true);
    expect(session.getState().undoStack).toHaveLength(1);
    expect(getCellBorderStyle(engine.getState().sheets[sheetId]!.borderEdges, 1, 0, "top"))
      .toMatchObject({ color: "#ef4444", width: 3 });
    expect(getCellBorderStyle(engine.getState().sheets[sheetId]!.borderEdges, 1, 0, "right"))
      .toBeUndefined();

    session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });
    expect(getCellBorderStyle(engine.getState().sheets[sheetId]!.borderEdges, 1, 0, "top"))
      .toBeUndefined();
    expect(getCellBorderStyle(engine.getState().sheets[sheetId]!.borderEdges, 1, 0, "right"))
      .toMatchObject({ color: "#2563eb", width: 1 });

    session.toolbar.executeHistoryClipboardCommand({ kind: "redo" });
    expect(getCellBorderStyle(engine.getState().sheets[sheetId]!.borderEdges, 1, 0, "top"))
      .toMatchObject({ color: "#ef4444", width: 3 });
  });

  it("keeps table metadata coherent and undoes the table fill as one snapshot", () => {
    const { engine, session, sheetId } = setup();
    engine.setCellInput(sheetId, 0, 0, "Value");
    engine.setCellInput(sheetId, 0, 1, "Double");
    engine.setCellInput(sheetId, 1, 0, "3");
    engine.setCellInput(sheetId, 2, 0, "4");
    engine.setCellInput(sheetId, 1, 1, "=A2*2");
    session.selection.setRange({ row: 0, col: 0 }, { row: 2, col: 1 });
    const table = session.tables.createFromSelection({ name: "FillTable" });
    expect(table).not.toBeNull();
    const historyBeforeFill = session.getState().undoStack.length;

    session.selection.setRange({ row: 1, col: 1 }, { row: 2, col: 1 });
    expect(session.fill.execute({ kind: "fillSelection", direction: "down" })).toBe(true);
    expect(value(engine, sheetId, 2, 1)).toBe(8);
    expect(engine.getState().tables[table!.id]?.range).toEqual(table!.range);
    expect(session.getState().undoStack).toHaveLength(historyBeforeFill + 1);

    session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });
    expect(engine.getState().tables[table!.id]?.range).toEqual(table!.range);
    expect(value(engine, sheetId, 2, 1)).toBeNull();
  });

  it("does not record history when destination validation rejects a fill", () => {
    const { engine, session, sheetId } = setup();
    engine.setCellInput(sheetId, 0, 0, "North");
    engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      values: ["South"],
      allowBlank: false,
      invalidBehavior: "reject",
    });
    engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 1, col: 0 }, end: { row: 1, col: 0 } }],
      values: ["East"],
      allowBlank: false,
      invalidBehavior: "reject",
    });
    engine.patchBorderEdges(sheetId, [{
      key: createBorderEdgeKey("vertical", 0, 0),
      owner: "end",
      style: { color: "#ef4444", width: 3, lineStyle: "solid" },
    }, {
      key: createBorderEdgeKey("vertical", 0, 1),
      owner: "end",
      style: { color: "#2563eb", width: 1, lineStyle: "dashed" },
    }]);
    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 0 });

    expect(session.fill.execute({ kind: "fillSelection", direction: "down" })).toBe(false);
    expect(session.getState().undoStack).toHaveLength(0);
    expect(value(engine, sheetId, 1, 0)).toBeNull();
    expect(engine.getDataValidationRule(sheetId, { row: 1, col: 0 })?.condition)
      .toMatchObject({ kind: "list", source: { kind: "literal", values: ["East"] } });
    expect(getCellBorderStyle(engine.getState().sheets[sheetId]!.borderEdges, 1, 0, "left"))
      .toMatchObject({ color: "#2563eb", width: 1, lineStyle: "dashed" });
  });

  it("copies validation and restores prior destination rules with fill undo/redo", () => {
    const { engine, session, sheetId } = setup();
    engine.setCellInput(sheetId, 0, 0, "Seed");
    engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      values: ["Seed"],
      invalidBehavior: "reject",
    });
    engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 1, col: 0 }, end: { row: 2, col: 0 } }],
      values: ["Previous"],
      invalidBehavior: "reject",
    });
    session.selection.setRange({ row: 0, col: 0 }, { row: 2, col: 0 });

    expect(session.fill.execute({ kind: "fillSelection", direction: "down" })).toBe(true);
    expect(engine.getDataValidationRule(sheetId, { row: 2, col: 0 })?.condition)
      .toMatchObject({ kind: "list", source: { kind: "literal", values: ["Seed"] } });
    session.toolbar.executeHistoryClipboardCommand({ kind: "undo" });
    expect(engine.getDataValidationRule(sheetId, { row: 2, col: 0 })?.condition)
      .toMatchObject({ kind: "list", source: { kind: "literal", values: ["Previous"] } });
    session.toolbar.executeHistoryClipboardCommand({ kind: "redo" });
    expect(engine.getDataValidationRule(sheetId, { row: 2, col: 0 })?.condition)
      .toMatchObject({ kind: "list", source: { kind: "literal", values: ["Seed"] } });
  });
});
