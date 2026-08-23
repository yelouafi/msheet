import { createBorderEdgeKey } from "@msheet/core/borders";
import { describe, expect, it, vi } from "vitest";
import { SpreadsheetEngine } from "../SpreadsheetEngine";

describe("workbook history checkpoint contract", () => {
  it("exposes frozen opaque handles that only their source runtime can restore", () => {
    const engine = new SpreadsheetEngine({ cols: 4, persistence: null, rows: 4 });
    const sheetId = engine.getState().sheetOrder[0]!;
    expect(engine.setCellInput(sheetId, 0, 0, "before")).toEqual({ ok: true });
    const checkpoint = engine.captureDocumentHistoryCheckpoint();

    expect(Object.isFrozen(checkpoint)).toBe(true);
    expect(Object.keys(checkpoint)).toEqual([]);
    expect("replaceDocument" in engine).toBe(false);
    expect("restoreCellSnapshot" in engine).toBe(false);
    expect("restoreCellRangeSnapshot" in engine).toBe(false);

    expect(engine.setCellInput(sheetId, 0, 0, "after")).toEqual({ ok: true });
    expect(engine.restoreHistoryCheckpoint(checkpoint)).toBe(true);
    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe("before");

    const foreign = new SpreadsheetEngine({ cols: 4, persistence: null, rows: 4 });
    expect(foreign.restoreHistoryCheckpoint(checkpoint)).toBe(false);
  });

  it("constructs from an owned document without retaining caller references", () => {
    const source = new SpreadsheetEngine({ cols: 4, persistence: null, rows: 4 });
    const sheetId = source.getState().sheetOrder[0]!;
    expect(source.setCellInput(sheetId, 0, 0, "owned")).toEqual({ ok: true });
    const document = source.createWorkbookDocument();
    const restored = SpreadsheetEngine.fromDocument(document, { persistence: null });

    document.sheets[sheetId]!.cells["0,0"]!.input = "caller mutation";
    document.sheetOrder.length = 0;

    expect(restored.getCellData(sheetId, 0, 0)?.input).toBe("owned");
    expect(restored.getState().sheetOrder).toEqual([sheetId]);
  });

  it("continues generated sheet ids after sparse imported ids", () => {
    const source = new SpreadsheetEngine({ cols: 4, persistence: null, rows: 4 });
    const document = source.createWorkbookDocument();
    const originalSheetId = document.sheetOrder[0]!;
    const importedSheetId = "sheet_9";
    document.sheets[importedSheetId] = {
      ...document.sheets[originalSheetId]!,
      id: importedSheetId,
    };
    delete document.sheets[originalSheetId];
    document.sheetOrder = [importedSheetId];

    const restored = SpreadsheetEngine.fromDocument(document, { persistence: null });
    expect(restored.addSheet()).toBe("sheet_10");
    expect(restored.getState().sheetOrder).toEqual([importedSheetId, "sheet_10"]);
  });

  it("rejects an invalid document while the candidate runtime is unpublished", () => {
    const source = new SpreadsheetEngine({ cols: 4, persistence: null, rows: 4 });
    const document = source.createWorkbookDocument();
    expect(() => SpreadsheetEngine.fromDocument({
      ...document,
      sheetOrder: [],
    }, { persistence: null })).toThrow(TypeError);
  });
});

describe("atomic metadata bundles", () => {
  it("clears formatting, borders, and conditional formats in one publication while preserving validation", () => {
    const engine = new SpreadsheetEngine({ cols: 4, persistence: null, rows: 4 });
    const sheetId = engine.getState().sheetOrder[0]!;
    const range = { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } };
    const borderKey = createBorderEdgeKey("horizontal", 0, 0);
    expect(engine.setCellInput(sheetId, 0, 0, "kept")).toEqual({ ok: true });
    expect(engine.formatCells(sheetId, [{ row: 0, col: 0 }], { bold: true })).toEqual({ ok: true });
    expect(engine.patchBorderEdges(sheetId, [{ key: borderKey, owner: "end", style: {
      color: "#dc2626",
      lineStyle: "solid",
      width: 2,
    } }])).toEqual({ ok: true });
    expect(engine.addConditionalFormatRule(sheetId, {
      ranges: [range],
      condition: { type: "formula", formula: "=TRUE" },
      format: { italic: true },
    })).not.toBeNull();
    expect(engine.addListDataValidationRule(sheetId, {
      ranges: [range],
      values: ["kept"],
    })).not.toBeNull();

    const revision = engine.getRuntimeRevision();
    const listener = vi.fn();
    engine.subscribe(listener);
    expect(engine.clearRangeFormattingBundle(
      sheetId,
      [{ row: 0, col: 0 }],
      [range],
      [{ key: borderKey, owner: "end", style: null }],
    )).toEqual({ ok: true });

    expect(engine.getRuntimeRevision()).toBe(revision + 1);
    expect(listener).toHaveBeenCalledOnce();
    expect(engine.getCellData(sheetId, 0, 0)).toMatchObject({ input: "kept" });
    expect(engine.getCellData(sheetId, 0, 0)?.format).toBeUndefined();
    expect(engine.getSheet(sheetId)?.borderEdges[borderKey]).toBeUndefined();
    expect(engine.getSheet(sheetId)?.conditionalFormats).toBeUndefined();
    expect(engine.getDataValidationRule(sheetId, { row: 0, col: 0 })).not.toBeNull();
  });

  it("moves validation metadata across sheets in one owned publication", () => {
    const engine = new SpreadsheetEngine({ cols: 4, persistence: null, rows: 4 });
    const sourceSheetId = engine.getState().sheetOrder[0]!;
    const targetSheetId = engine.addSheet();
    const sourceRange = { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } };
    const targetRange = { start: { row: 5, col: 5 }, end: { row: 5, col: 5 } };
    expect(engine.addListDataValidationRule(sourceSheetId, {
      ranges: [sourceRange],
      values: ["A", "B"],
    })).not.toBeNull();
    const rule = engine.getDataValidationRules(sourceSheetId)[0]!;

    const revision = engine.getRuntimeRevision();
    const listener = vi.fn();
    engine.subscribe(listener);
    expect(engine.replaceDataValidationRangeBundle({
      source: { sheetId: sourceSheetId, ranges: [sourceRange] },
      target: {
        sheetId: targetSheetId,
        ranges: [targetRange],
        rules: [{ ...rule, ranges: [targetRange] }],
      },
    })).toBe(true);

    targetRange.end.row = 99;
    rule.ranges[0]!.end.row = 99;
    expect(engine.getRuntimeRevision()).toBe(revision + 1);
    expect(listener).toHaveBeenCalledOnce();
    expect(engine.getDataValidationRule(sourceSheetId, { row: 0, col: 0 })).toBeNull();
    expect(engine.getSheetGridSize(targetSheetId)).toEqual({ rows: 6, cols: 6 });
    expect(engine.getDataValidationRule(targetSheetId, { row: 5, col: 5 })).not.toBeNull();
    expect(engine.getDataValidationRule(targetSheetId, { row: 99, col: 5 })).toBeNull();
  });
});
