import { describe, expect, it } from "vitest";
import { createBorderEdgeKey } from "@msheet/core/borders";
import { numberBackend } from "@msheet/core/numeric";
import { SpreadsheetEngine } from "@msheet/workbook";
import {
  cellValueToClipboardText,
  cloneClipboard,
  isSpreadsheetClipboardPayload,
  parseTSV,
  stringifyTSV,
  type SpreadsheetClipboard,
} from "../clipboard";
import type {
  ConditionalFormatRule,
  DataValidationRule,
} from "@msheet/core/types";
import { SpreadsheetSession } from "../SpreadsheetSession";

describe("session clipboard helpers", () => {
  it("round-trips quoted TSV fields", () => {
    const rows = [
      ["plain", "with\ttab"],
      ["with\nline", "with \"quote\""],
    ];

    expect(parseTSV(stringifyTSV(rows))).toEqual(rows);
  });

  it("parses empty, escaped, multiline, and unquoted quote fields", () => {
    expect(parseTSV(
      "\"\"\t\"a\"\"b\"\r\nplain\"quote\"\t\"line\nvalue\"\n",
    )).toEqual([
      ["", "a\"b"],
      ["plain\"quote\"", "line\nvalue"],
    ]);
  });

  it("clones rich clipboard payload data", () => {
    const runtimeIdentity = new SpreadsheetEngine({ persistence: null }).getRuntimeIdentity();
    const conditionalFormat: ConditionalFormatRule = {
      id: "cf-1",
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      priority: 0,
      condition: { type: "text", operator: "contains", value: "A" },
      format: { italic: true },
    };
    const validationRule: DataValidationRule = {
      id: "dv-1",
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      condition: { kind: "list", source: { kind: "literal", values: ["A", "B"] } },
      invalidBehavior: "reject",
      allowBlank: true,
    };
    const clipboard: SpreadsheetClipboard = {
      cells: {
        "0,0": {
          input: "A",
          format: { bold: true },
          valueText: "A",
        },
      },
      borderEdges: {
        "horizontal:0:0": {
          end: {
            order: 1,
            style: { color: "#112233", lineStyle: "dashed", width: 2 },
          },
        },
      },
      conditionalFormats: [conditionalFormat],
      dataValidationRules: [validationRule],
      columnWidths: { 0: 120, 1: null },
      bounds: {
        topLeft: { row: 0, col: 0 },
        bottomRight: { row: 0, col: 0 },
      },
      sourceSheetId: "sheet-1",
      sourceSheetName: "Sheet1",
      copySource: { runtimeIdentity },
    };

    const cloned = cloneClipboard(clipboard);
    expect(cloned.sourceSheetName).toBe("Sheet1");
    expect(cloned.copySource?.runtimeIdentity).toBe(runtimeIdentity);
    cloned.cells["0,0"]!.format!.bold = false;
    cloned.borderEdges!["horizontal:0:0"]!.end!.style.color = "#ffffff";
    cloned.conditionalFormats![0]!.ranges[0]!.start.row = 4;
    const clonedSource = cloned.dataValidationRules?.[0]?.condition;
    if (clonedSource?.kind === "list" && clonedSource.source.kind === "literal") {
      clonedSource.source.values[0] = "Changed";
    }
    cloned.columnWidths![0] = 240;

    expect(clipboard.cells["0,0"]?.format?.bold).toBe(true);
    expect(clipboard.borderEdges!["horizontal:0:0"]!.end!.style.color)
      .toBe("#112233");
    expect(conditionalFormat.ranges[0]!.start.row).toBe(0);
    expect(
      validationRule.condition.kind === "list"
      && validationRule.condition.source.kind === "literal"
        ? validationRule.condition.source.values
        : [],
    ).toEqual(["A", "B"]);
    expect(clipboard.columnWidths![0]).toBe(120);
  });

  it("captures every Workbook range-transfer store through the shared builder", () => {
    const engine = new SpreadsheetEngine({ persistence: null, rows: 8, cols: 8 });
    const session = new SpreadsheetSession(engine);
    const sheetId = session.getState().activeSheetId;
    engine.setCellInput(sheetId, 0, 0, "A");
    engine.formatCells(sheetId, [{ row: 0, col: 0 }], { bold: true });
    const borderKey = createBorderEdgeKey("horizontal", 0, 0);
    engine.patchBorderEdges(sheetId, [{
      key: borderKey,
      owner: "end",
      style: { color: "#112233", lineStyle: "dashed", width: 2 },
    }]);
    engine.addConditionalFormatRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      condition: { type: "text", operator: "contains", value: "A" },
      format: { italic: true },
    });
    engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      values: ["A", "B"],
      invalidBehavior: "warn",
    });
    engine.setColumnWidth(sheetId, 0, 144);

    session.selection.setActiveCell({ row: 0, col: 0 });
    session.clipboard.copy();
    const payload = session.clipboard.getPayload();
    const clipboard = payload?.clipboard;

    expect(isSpreadsheetClipboardPayload(payload)).toBe(true);
    expect(isSpreadsheetClipboardPayload({
      clipboard: { ...clipboard, sourceSheetName: undefined },
      clipboardMode: "copy",
    })).toBe(false);
    expect(isSpreadsheetClipboardPayload({
      clipboard: { ...clipboard, copySource: { runtimeIdentity: "foreign" } },
      clipboardMode: "copy",
    })).toBe(false);

    expect(clipboard?.cells["0,0"]).toMatchObject({
      input: "A",
      format: { bold: true },
    });
    expect(clipboard?.borderEdges?.[borderKey]?.end?.style).toMatchObject({
      color: "#112233",
      lineStyle: "dashed",
      width: 2,
    });
    expect(clipboard?.conditionalFormats).toHaveLength(1);
    expect(clipboard?.dataValidationRules).toHaveLength(1);
    expect(clipboard?.columnWidths).toEqual({ 0: 144 });
    expect(clipboard?.sourceSheetName).toBe("Sheet1");
    expect(clipboard?.copySource?.runtimeIdentity).toBe(engine.getRuntimeIdentity());
    expect(clipboard).not.toHaveProperty("merges");
  });

  it("keeps the existing clipboard when copy or cut intersects a merge", () => {
    const engine = new SpreadsheetEngine({ persistence: null, rows: 8, cols: 8 });
    const session = new SpreadsheetSession(engine);
    const sheetId = session.getState().activeSheetId;
    engine.setCellInput(sheetId, 0, 0, "existing clipboard");
    session.selection.setActiveCell({ row: 0, col: 0 });
    session.clipboard.copy();
    const clipboardBefore = session.clipboard.getPayload();

    engine.setCellInput(sheetId, 2, 2, "merged source");
    expect(engine.mergeRange(sheetId, {
      topLeft: { row: 2, col: 2 },
      bottomRight: { row: 2, col: 3 },
    })).toMatchObject({ ok: true, changed: true });
    session.selection.setRange({ row: 2, col: 2 }, { row: 2, col: 3 });

    expect(session.clipboard.copySelectionAsTSV()).toBe("");
    session.clipboard.copy();
    expect(session.clipboard.getPayload()).toEqual(clipboardBefore);
    session.clipboard.cut();
    expect(session.clipboard.getPayload()).toEqual(clipboardBefore);
    expect(session.getState()).toMatchObject({
      clipboardMode: "copy",
      clipboardOverlayVisible: true,
    });
  });

  it("rejects a cut paste when its live source begins intersecting a merge", () => {
    const engine = new SpreadsheetEngine({ persistence: null, rows: 8, cols: 8 });
    const session = new SpreadsheetSession(engine);
    const sheetId = session.getState().activeSheetId;
    engine.setCellInput(sheetId, 0, 0, "cut source");
    engine.setCellInput(sheetId, 0, 1, "covered source");
    session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 1 });
    session.clipboard.cut();

    expect(engine.mergeRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 0, col: 1 },
    })).toMatchObject({ ok: true, changed: true });
    session.selection.setActiveCell({ row: 4, col: 4 });
    const documentBefore = engine.createDocumentSnapshot();
    const historyBefore = {
      head: session.getState().historyHeadVersion,
      redo: session.getState().redoStack.map((entry) => entry.kind),
      undo: session.getState().undoStack.map((entry) => entry.kind),
    };
    const clipboardBefore = session.clipboard.getPayload();

    expect(session.clipboard.paste()).toEqual({ ok: true });
    expect(engine.createDocumentSnapshot()).toEqual(documentBefore);
    expect({
      head: session.getState().historyHeadVersion,
      redo: session.getState().redoStack.map((entry) => entry.kind),
      undo: session.getState().undoStack.map((entry) => entry.kind),
    }).toEqual(historyBefore);
    expect(session.clipboard.getPayload()).toEqual(clipboardBefore);
    expect(session.clipboard.getOverlayModel()).toEqual({
      hasClipboard: true,
      mode: "cut",
      visible: false,
    });
    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe("cut source");
    expect(engine.getSheet(sheetId)?.merges).toEqual({
      "0,0": {
        start: { row: 0, col: 0 },
        end: { row: 0, col: 1 },
      },
    });
    expect(engine.getCellData(sheetId, 4, 4)).toBeUndefined();
  });

  it("serializes scalar values for plain-text clipboard data", () => {
    expect(cellValueToClipboardText(null)).toBe("");
    expect(cellValueToClipboardText("hello")).toBe("hello");
    expect(cellValueToClipboardText(true)).toBe("TRUE");
    expect(cellValueToClipboardText(numberBackend.fromNumber(12.5))).toBe("12.5");
  });
});
