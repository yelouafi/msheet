import type { DeepReadonly } from "@msheet/core/readonly";
import { describe, expect, it } from "vitest";
import {
  createBorderEdgeKey,
  getCellBorderStyle,
} from "@msheet/core/borders";
import type {
  CellCommentThread,
  CellCoord,
  ConditionalFormatRule,
} from "@msheet/core/types";
import {SpreadsheetEngine} from "@msheet/workbook";
import { SpreadsheetSession } from "../SpreadsheetSession";
import { expectCopiedCommentThread } from "./helpers/copied-comment-thread";

const THREAD: CellCommentThread = {
  persons: [{
    id: "11111111-1111-4111-8111-111111111111",
    displayName: "Ada",
  }],
  comments: [{
    id: "22222222-2222-4222-8222-222222222222",
    personId: "11111111-1111-4111-8111-111111111111",
    createdAt: "2026-08-21T10:00:00.000Z",
    text: "Rich cell comment",
  }],
};

interface RichCellSpec {
  borderColor: string;
  formatColor: string;
  label: string;
}

function createHarness() {
  const engine = new SpreadsheetEngine({ persistence: null, rows: 12, cols: 8 });
  const session = new SpreadsheetSession(engine);
  return { engine, session, sheetId: session.getState().activeSheetId };
}

function addRichCell(
  engine: SpreadsheetEngine,
  sheetId: string,
  coord: CellCoord,
  spec: RichCellSpec,
): void {
  expect(engine.writeCells([{
    kind: "input",
    sheetId,
    ...coord,
    input: spec.label,
    format: { bgColor: spec.formatColor, bold: true },
    hyperlink: {
      kind: "external",
      target: `https://example.test/${spec.label}`,
    },
    note: { author: "Ada", text: `${spec.label} note` },
    commentThread: THREAD,
  }])).toEqual({ ok: true });
  expect(engine.patchBorderEdges(sheetId, [{
    key: createBorderEdgeKey("horizontal", coord.row, coord.col),
    owner: "end",
    style: {
      color: spec.borderColor,
      lineStyle: "dashed",
      width: 2,
    },
  }])).toEqual({ ok: true });
  expect(engine.addListDataValidationRule(sheetId, {
    ranges: [{ start: coord, end: coord }],
    values: [spec.label],
    invalidBehavior: "warn",
  })).not.toBeNull();
  expect(engine.addConditionalFormatRule(sheetId, {
    ranges: [{ start: coord, end: coord }],
    condition: { type: "text", operator: "contains", value: spec.label },
    format: { textColor: spec.borderColor },
  })).not.toBeNull();
}

function ruleContainsCoord(
  rule: DeepReadonly<ConditionalFormatRule>,
  coord: CellCoord,
): boolean {
  return rule.ranges.some((range) => {
    const top = Math.min(range.start.row, range.end.row);
    const bottom = Math.max(range.start.row, range.end.row);
    const left = Math.min(range.start.col, range.end.col);
    const right = Math.max(range.start.col, range.end.col);
    return coord.row >= top
      && coord.row <= bottom
      && coord.col >= left
      && coord.col <= right;
  });
}

function expectRichCell(
  engine: SpreadsheetEngine,
  sheetId: string,
  coord: CellCoord,
  spec: RichCellSpec,
  copied = false,
): void {
  const cell = engine.getCellData(sheetId, coord.row, coord.col);
  expect(cell).toMatchObject({
    input: spec.label,
    format: { bgColor: spec.formatColor, bold: true },
    hyperlink: { target: `https://example.test/${spec.label}` },
    note: { author: "Ada", text: `${spec.label} note` },
  });
  if (copied) expectCopiedCommentThread(cell?.commentThread, THREAD);
  else expect(cell?.commentThread).toEqual(THREAD);
  expect(engine.getDataValidationRule(sheetId, coord)?.condition).toMatchObject({
    kind: "list",
    values: [spec.label],
  });
  const conditionalFormat = engine.getState().sheets[sheetId]!.conditionalFormats
    ?.find((rule) => ruleContainsCoord(rule, coord));
  expect(conditionalFormat?.condition).toEqual({
    type: "text",
    operator: "contains",
    value: spec.label,
  });
  expect(getCellBorderStyle(
    engine.getSheet(sheetId)?.borderEdges,
    coord.row,
    coord.col,
    "top",
  )).toMatchObject({
    color: spec.borderColor,
    lineStyle: "dashed",
    width: 2,
  });
}

describe("clipboard insert cell-bundle semantics", () => {
  it("copies the source bundle and shifts the destination bundle down atomically", () => {
    const { engine, session, sheetId } = createHarness();
    const source = { row: 6, col: 1 };
    const target = { row: 1, col: 1 };
    const shiftedTarget = { row: 2, col: 1 };
    const shiftedSource = { row: 7, col: 1 };
    const sourceSpec = {
      label: "source",
      formatColor: "#dbeafe",
      borderColor: "#2563eb",
    };
    const targetSpec = {
      label: "target",
      formatColor: "#dcfce7",
      borderColor: "#16a34a",
    };
    addRichCell(engine, sheetId, source, sourceSpec);
    addRichCell(engine, sheetId, target, targetSpec);
    engine.setCellInput(sheetId, 0, 4, "=B2");

    session.selection.setActiveCell(source);
    session.clipboard.copy();
    session.selection.setActiveCell(target);
    const before = engine.createDocumentSnapshot();

    expect(session.clipboard.insertCells("down")).toBe(true);
    expectRichCell(engine, sheetId, target, sourceSpec, true);
    expectRichCell(engine, sheetId, shiftedTarget, targetSpec);
    expectRichCell(engine, sheetId, shiftedSource, sourceSpec);
    expect(engine.getCellData(sheetId, 0, 4)?.input).toBe("=B3");
    expect(session.getState().undoStack.map((entry) => entry.kind)).toEqual(["snapshot"]);

    const after = engine.createDocumentSnapshot();
    session.undo();
    expect(engine.createDocumentSnapshot()).toEqual(before);
    session.redo();
    expect(engine.createDocumentSnapshot()).toEqual(after);
  });

  it("cuts a cross-sheet bundle and shifts the destination bundle right atomically", () => {
    const { engine, session, sheetId: sourceSheetId } = createHarness();
    const targetSheetId = engine.addSheet();
    const source = { row: 2, col: 2 };
    const target = { row: 1, col: 1 };
    const shiftedTarget = { row: 1, col: 2 };
    const sourceSpec = {
      label: "cut-source",
      formatColor: "#fef3c7",
      borderColor: "#d97706",
    };
    const targetSpec = {
      label: "right-target",
      formatColor: "#fce7f3",
      borderColor: "#db2777",
    };
    addRichCell(engine, sourceSheetId, source, sourceSpec);
    addRichCell(engine, targetSheetId, target, targetSpec);
    engine.setCellInput(targetSheetId, 0, 4, "=B2");

    session.sheets.setActiveSheet(sourceSheetId);
    session.selection.setActiveCell(source);
    session.clipboard.cut();
    session.sheets.setActiveSheet(targetSheetId);
    session.selection.setActiveCell(target);
    const before = engine.createDocumentSnapshot();

    expect(session.clipboard.insertCells("right")).toBe(true);
    expectRichCell(engine, targetSheetId, target, sourceSpec);
    expectRichCell(engine, targetSheetId, shiftedTarget, targetSpec);
    expect(engine.getCellData(targetSheetId, 0, 4)?.input).toBe("=C2");
    expect(engine.getCellData(sourceSheetId, source.row, source.col)).toBeUndefined();
    expect(engine.getDataValidationRule(sourceSheetId, source)).toBeNull();
    expect(engine.getState().sheets[sourceSheetId]!.conditionalFormats ?? []).toEqual([]);
    expect(getCellBorderStyle(
      engine.getSheet(sourceSheetId)?.borderEdges,
      source.row,
      source.col,
      "top",
    )).toBeUndefined();
    expect(session.getState().undoStack.map((entry) => entry.kind)).toEqual(["snapshot"]);

    const after = engine.createDocumentSnapshot();
    session.undo();
    expect(engine.createDocumentSnapshot()).toEqual(before);
    session.redo();
    expect(engine.createDocumentSnapshot()).toEqual(after);
  });

  it("preserves a remaining multi-range conditional-format anchor on ordinary cut-paste", () => {
    const { engine, session, sheetId: sourceSheetId } = createHarness();
    const targetSheetId = engine.addSheet();
    const source = { row: 0, col: 0 };
    const outside = { row: 4, col: 4 };
    const target = { row: 0, col: 1 };
    engine.setCellInput(sourceSheetId, source.row, source.col, "1");
    const sourceRuleId = engine.addConditionalFormatRule(sourceSheetId, {
      ranges: [
        { start: source, end: source },
        { start: outside, end: outside },
      ],
      condition: { type: "formula", formula: "=A1=1" },
      format: { bold: true },
    });
    expect(sourceRuleId).not.toBeNull();

    session.sheets.setActiveSheet(sourceSheetId);
    session.selection.setActiveCell(source);
    session.clipboard.cut();
    session.sheets.setActiveSheet(targetSheetId);
    session.selection.setActiveCell(target);

    expect(session.clipboard.paste()).toEqual({ ok: true });
    expect(engine.getState().sheets[sourceSheetId]!.conditionalFormats
      ?.find((rule) => rule.id === sourceRuleId)).toMatchObject({
      ranges: [{ start: outside, end: outside }],
      condition: { type: "formula", formula: "=E5=1" },
    });
    expect(engine.getState().sheets[targetSheetId]!.conditionalFormats
      ?.find((rule) => ruleContainsCoord(rule, target))?.condition).toEqual({
      type: "formula",
      formula: "=B1=1",
    });
  });

  it("applies the insert shift before the cut move in pasted formula bundles", () => {
    const { engine, session, sheetId: sourceSheetId } = createHarness();
    const targetSheetId = engine.addSheet();
    const source = { row: 0, col: 0 };
    const outside = { row: 4, col: 4 };
    const target = { row: 0, col: 1 };

    engine.setCellInput(sourceSheetId, source.row, source.col, "=A1+Sheet2!B2");
    engine.setCellInput(sourceSheetId, outside.row, outside.col, "outside");
    engine.setCellInput(targetSheetId, 1, 1, "1");
    expect(engine.addCustomFormulaDataValidationRule(sourceSheetId, {
      ranges: [{ start: source, end: source }],
      formula: "=AND(A1=\"moved\",Sheet2!B2=1)",
      formulaAnchor: source,
      invalidBehavior: "warn",
    })).not.toBeNull();
    expect(engine.addCustomFormulaDataValidationRule(sourceSheetId, {
      ranges: [{ start: outside, end: outside }],
      formula: "=Sheet2!B2=1",
      formulaAnchor: outside,
      invalidBehavior: "warn",
    })).not.toBeNull();
    expect(engine.addConditionalFormatRule(sourceSheetId, {
      ranges: [{ start: source, end: source }],
      condition: { type: "formula", formula: "=AND(A1=\"moved\",Sheet2!B2=1)" },
      format: { bold: true },
    })).not.toBeNull();
    expect(engine.addConditionalFormatRule(sourceSheetId, {
      ranges: [{ start: outside, end: outside }],
      condition: { type: "formula", formula: "=AND(A1=1,Sheet2!B2=1)" },
      format: { italic: true },
    })).not.toBeNull();
    const multiRangeRuleId = engine.addConditionalFormatRule(sourceSheetId, {
      ranges: [
        { start: source, end: source },
        { start: outside, end: outside },
      ],
      condition: { type: "formula", formula: "=A1=1" },
      format: { underline: true },
    });
    expect(multiRangeRuleId).not.toBeNull();

    session.sheets.setActiveSheet(sourceSheetId);
    session.selection.setActiveCell(source);
    session.clipboard.cut();
    session.sheets.setActiveSheet(targetSheetId);
    session.selection.setActiveCell(target);
    const before = engine.createDocumentSnapshot();

    expect(session.clipboard.insertCells("down")).toBe(true);
    expect(engine.getCellData(targetSheetId, 2, 1)?.input).toBe("1");
    expect(engine.getCellData(targetSheetId, target.row, target.col)?.input)
      .toBe("=B1+Sheet2!B3");
    expect(engine.getDataValidationRule(targetSheetId, target)?.condition).toMatchObject({
      kind: "customFormula",
      formula: "=AND(B1=\"moved\",Sheet2!B3=1)",
      formulaAnchor: target,
    });
    expect(engine.getDataValidationRule(sourceSheetId, outside)?.condition).toMatchObject({
      kind: "customFormula",
      formula: "=Sheet2!B3=1",
      formulaAnchor: outside,
    });
    expect(engine.getState().sheets[targetSheetId]!.conditionalFormats
      ?.find((rule) => ruleContainsCoord(rule, target) && rule.format.bold)?.condition).toEqual({
      type: "formula",
      formula: "=AND(B1=\"moved\",Sheet2!B3=1)",
    });
    expect(engine.getState().sheets[sourceSheetId]!.conditionalFormats
      ?.find((rule) => ruleContainsCoord(rule, outside) && rule.format.italic)?.condition).toEqual({
      type: "formula",
      formula: "=AND(Sheet2!B1=1,Sheet2!B3=1)",
    });
    expect(engine.getState().sheets[sourceSheetId]!.conditionalFormats
      ?.find((rule) => rule.id === multiRangeRuleId)).toMatchObject({
      ranges: [{ start: outside, end: outside }],
      condition: { type: "formula", formula: "=E5=1" },
    });
    expect(engine.getState().sheets[targetSheetId]!.conditionalFormats
      ?.some((rule) => ruleContainsCoord(rule, target)
        && rule.condition.type === "formula"
        && rule.condition.formula === "=B1=1")).toBe(true);

    const after = engine.createDocumentSnapshot();
    session.undo();
    expect(engine.createDocumentSnapshot()).toEqual(before);
    session.redo();
    expect(engine.createDocumentSnapshot()).toEqual(after);
  });

  it("applies the insert shift before translating copied formula bundles", () => {
    const { engine, session, sheetId: sourceSheetId } = createHarness();
    const targetSheetId = engine.addSheet();
    const source = { row: 0, col: 0 };
    const target = { row: 0, col: 1 };

    engine.setCellInput(sourceSheetId, source.row, source.col, "=Sheet2!B2");
    engine.setCellInput(targetSheetId, 1, 1, "1");
    expect(engine.addCustomFormulaDataValidationRule(sourceSheetId, {
      ranges: [{ start: source, end: source }],
      formula: "=Sheet2!B2=1",
      formulaAnchor: source,
      invalidBehavior: "warn",
    })).not.toBeNull();
    expect(engine.addConditionalFormatRule(sourceSheetId, {
      ranges: [{ start: source, end: source }],
      condition: { type: "formula", formula: "=Sheet2!B2=1" },
      format: { bold: true },
    })).not.toBeNull();

    session.sheets.setActiveSheet(sourceSheetId);
    session.selection.setActiveCell(source);
    session.clipboard.copy();
    session.sheets.setActiveSheet(targetSheetId);
    session.selection.setActiveCell(target);

    expect(session.clipboard.insertCells("down")).toBe(true);
    expect(engine.getCellData(targetSheetId, 2, 1)?.input).toBe("1");
    expect(engine.getCellData(targetSheetId, target.row, target.col)?.input)
      .toBe("=Sheet2!C3");
    expect(engine.getDataValidationRule(targetSheetId, target)?.condition).toMatchObject({
      kind: "customFormula",
      formula: "=Sheet2!C3=1",
      formulaAnchor: target,
    });
    expect(engine.getDataValidationRule(sourceSheetId, source)?.condition).toMatchObject({
      kind: "customFormula",
      formula: "=Sheet2!B3=1",
      formulaAnchor: source,
    });
    expect(engine.getState().sheets[targetSheetId]!.conditionalFormats
      ?.find((rule) => ruleContainsCoord(rule, target))?.condition).toEqual({
      type: "formula",
      formula: "=Sheet2!C3=1",
    });
    expect(engine.getState().sheets[sourceSheetId]!.conditionalFormats
      ?.find((rule) => ruleContainsCoord(rule, source))?.condition).toEqual({
      type: "formula",
      formula: "=Sheet2!B3=1",
    });
  });

  it("rolls the structural shift back when pasted validation rejects the source value", () => {
    const { engine, session, sheetId } = createHarness();
    engine.setCellInput(sheetId, 6, 1, "Blocked");
    expect(engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 6, col: 1 }, end: { row: 6, col: 1 } }],
      values: ["Allowed"],
      allowBlank: false,
      invalidBehavior: "reject",
    })).not.toBeNull();
    engine.setCellInput(sheetId, 1, 1, "shifted target");
    session.selection.setActiveCell({ row: 6, col: 1 });
    session.clipboard.copy();
    session.selection.setActiveCell({ row: 1, col: 1 });
    const before = engine.createDocumentSnapshot();

    expect(session.clipboard.insertCells("down")).toBe(false);

    expect(engine.createDocumentSnapshot()).toEqual(before);
    expect(session.getState().undoStack).toEqual([]);
    expect(session.getState().redoStack).toEqual([]);
    expect(session.getState().clipboardMode).toBe("copy");
  });
});
