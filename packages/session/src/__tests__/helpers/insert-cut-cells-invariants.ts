import { createBorderEdgeKey, getCellBorderStyle } from "@msheet/core/borders";
import type {
  CellCommentThread,
  CellCoord,
  CellRange,
  ConditionalFormatRule,
  DataValidationRule,
} from "@msheet/core/types";
import {
  createPivotRangeSource,
} from "@msheet/pivot";
import {
  SpreadsheetEngine,
  type DocumentSnapshot,
} from "@msheet/workbook";
import { expect } from "vitest";
import { SpreadsheetSession } from "../../SpreadsheetSession";

export type InsertCutScope = "same-sheet" | "cross-sheet";
export type InsertCutShift = "down" | "right";

export interface InsertCutCase {
  scope: InsertCutScope;
  shift: InsertCutShift;
}

export const INSERT_CUT_CASES: readonly InsertCutCase[] = [
  { scope: "same-sheet", shift: "down" },
  { scope: "same-sheet", shift: "right" },
  { scope: "cross-sheet", shift: "down" },
  { scope: "cross-sheet", shift: "right" },
];

export const INSERT_CUT_SOURCE_RANGE: CellRange = {
  start: { row: 1, col: 0 },
  end: { row: 2, col: 1 },
};

export const INSERT_CUT_TARGET_RANGE: CellRange = {
  start: { row: 4, col: 4 },
  end: { row: 5, col: 5 },
};

const SOURCE_BORDER_STYLE = {
  color: "#2563eb",
  lineStyle: "dashed" as const,
  width: 2,
};

const LANE_BORDER_STYLE = {
  color: "#16a34a",
  lineStyle: "double" as const,
  width: 3,
};

export const SOURCE_COMMENT_THREAD: CellCommentThread = {
  persons: [{
    id: "11111111-1111-4111-8111-111111111111",
    displayName: "Ada",
    userId: "ada@example.test",
  }],
  comments: [{
    id: "22222222-2222-4222-8222-222222222222",
    personId: "11111111-1111-4111-8111-111111111111",
    createdAt: "2026-08-22T10:00:00.000Z",
    text: "Move this rich cell",
    mentions: [{
      id: "33333333-3333-4333-8333-333333333333",
      personId: "11111111-1111-4111-8111-111111111111",
      startIndex: 0,
      length: 4,
    }],
  }],
};

export interface InsertCutHarness {
  auditConditionalFormatId: string;
  auditDataValidationId: string;
  auditSheetId: string;
  baselineDocument: DocumentSnapshot;
  case: InsertCutCase;
  chartObjectId: string;
  engine: SpreadsheetEngine;
  laneConditionalFormatId: string;
  laneDataValidationId: string;
  pivotSourceId: string;
  session: SpreadsheetSession;
  sourceConditionalFormatId: string;
  sourceDataValidationId: string;
  sourceFormula: string;
  sourceSheetId: string;
  tableId: string;
  targetSheetId: string;
}

export function shiftedTargetRange(shift: InsertCutShift): CellRange {
  return shiftRange(INSERT_CUT_TARGET_RANGE, shift, 1);
}

export function twiceShiftedTargetRange(shift: InsertCutShift): CellRange {
  return shiftRange(INSERT_CUT_TARGET_RANGE, shift, 2);
}

export function expectedAuditFormula(harness: InsertCutHarness): string {
  const targetName = sheetName(harness.engine, harness.targetSheetId);
  return `=${targetName}!E5&${targetName}!${shiftedTargetLabel(harness.case.shift)}`;
}

export function expectedMovedSourceFormula(harness: InsertCutHarness): string {
  const shiftedReference = harness.case.scope === "cross-sheet"
    ? `Report!${shiftedTargetLabel(harness.case.shift)}`
    : shiftedTargetLabel(harness.case.shift);
  return `=E5&"-"&${shiftedReference}`;
}

export function createInsertCutHarness(
  testCase: InsertCutCase,
): InsertCutHarness {
  const engine = new SpreadsheetEngine({ cols: 14, persistence: null, rows: 14 });
  const sourceSheetId = engine.getState().sheetOrder[0]!;
  expect(engine.renameSheet(sourceSheetId, "Inputs")).toBe(true);
  const targetSheetId = testCase.scope === "same-sheet"
    ? sourceSheetId
    : engine.addSheet();
  if (testCase.scope === "cross-sheet") {
    expect(engine.renameSheet(targetSheetId, "Report")).toBe(true);
  }
  const auditSheetId = engine.addSheet();
  expect(engine.renameSheet(auditSheetId, "Audit")).toBe(true);
  const session = new SpreadsheetSession(engine);

  const targetName = sheetName(engine, targetSheetId);
  const sourceFormula = testCase.scope === "cross-sheet"
    ? "=A2&\"-\"&Report!E5"
    : "=A2&\"-\"&E5";

  expect(engine.writeCells([{
    kind: "input",
    sheetId: sourceSheetId,
    row: 1,
    col: 0,
    input: "Source",
    format: {
      align: "center",
      bgColor: "#dbeafe",
      bold: true,
      textColor: "#1e3a8a",
    },
    hyperlink: {
      kind: "external",
      target: "https://example.test/source",
      tooltip: "source link",
    },
    note: { author: "Ada", text: "Source note" },
    commentThread: SOURCE_COMMENT_THREAD,
  }, {
    kind: "input",
    sheetId: sourceSheetId,
    row: 1,
    col: 1,
    input: sourceFormula,
    formulaMode: "canonical",
    format: { displayFormat: "0.00", italic: true },
  }, {
    kind: "input",
    sheetId: sourceSheetId,
    row: 2,
    col: 0,
    input: "10",
    format: { underline: true },
  }, {
    kind: "input",
    sheetId: sourceSheetId,
    row: 2,
    col: 1,
    input: "20",
    format: { wrapStyle: "wrap" },
  }])).toEqual({ ok: true });
  expect(engine.patchBorderEdges(sourceSheetId, [{
    key: createBorderEdgeKey("horizontal", 1, 0),
    owner: "end",
    style: SOURCE_BORDER_STYLE,
  }])).toEqual({ ok: true });
  const sourceConditionalFormatId = engine.addConditionalFormatRule(sourceSheetId, {
    ranges: [INSERT_CUT_SOURCE_RANGE],
    condition: { type: "text", operator: "contains", value: "Source" },
    format: { bgColor: "#eff6ff", bold: true },
  });
  const sourceDataValidationId = engine.addListDataValidationRule(sourceSheetId, {
    ranges: [INSERT_CUT_SOURCE_RANGE],
    values: ["Source", "10", "20"],
    allowBlank: true,
    invalidBehavior: "warn",
  });
  expect(sourceConditionalFormatId).not.toBeNull();
  expect(sourceDataValidationId).not.toBeNull();

  expect(engine.writeCells([{
    kind: "input",
    sheetId: targetSheetId,
    row: 4,
    col: 4,
    input: "Lane",
    format: { bgColor: "#dcfce7", italic: true, textColor: "#14532d" },
    hyperlink: {
      kind: "external",
      target: "https://example.test/lane",
    },
    note: { author: "Grace", text: "Shifted lane note" },
  }, {
    kind: "input",
    sheetId: targetSheetId,
    row: 4,
    col: 5,
    input: "Lane peer",
  }])).toEqual({ ok: true });
  const laneTail = shiftedTargetRange(testCase.shift).start;
  expect(engine.setCellInput(targetSheetId, laneTail.row, laneTail.col, "Lane tail"))
    .toEqual({ ok: true });
  expect(engine.patchBorderEdges(targetSheetId, [{
    key: createBorderEdgeKey("horizontal", 4, 4),
    owner: "end",
    style: LANE_BORDER_STYLE,
  }])).toEqual({ ok: true });
  const laneConditionalFormatId = engine.addConditionalFormatRule(targetSheetId, {
    ranges: [INSERT_CUT_TARGET_RANGE],
    condition: { type: "text", operator: "contains", value: "Lane" },
    format: { textColor: "#166534" },
  });
  const laneDataValidationId = engine.addListDataValidationRule(targetSheetId, {
    ranges: [INSERT_CUT_TARGET_RANGE],
    values: ["Lane", "Lane peer"],
    allowBlank: true,
    invalidBehavior: "warn",
  });
  expect(laneConditionalFormatId).not.toBeNull();
  expect(laneDataValidationId).not.toBeNull();

  expect(engine.defineNamedRange("MovedSource", {
    sheetId: sourceSheetId,
    start: INSERT_CUT_SOURCE_RANGE.start,
    end: INSERT_CUT_SOURCE_RANGE.end,
  })).toBe(true);
  expect(engine.defineNamedRange("ShiftedLane", {
    sheetId: targetSheetId,
    start: INSERT_CUT_TARGET_RANGE.start,
    end: INSERT_CUT_TARGET_RANGE.end,
  })).toBe(true);

  const auditFormula = `=Inputs!A2&${targetName}!E5`;
  expect(engine.setCellInput(auditSheetId, 0, 0, auditFormula)).toEqual({ ok: true });
  expect(engine.defineNamedFormula("ComposedOwner", {
    baseSheetId: auditSheetId,
    baseCell: { row: 0, col: 0 },
    refersTo: auditFormula,
  })).toBe(true);

  const auditConditionalFormatId = engine.addConditionalFormatRule(auditSheetId, {
    ranges: [{ start: { row: 4, col: 0 }, end: { row: 4, col: 0 } }],
    condition: { type: "formula", formula: `${auditFormula}<>\"\"` },
    format: { bold: true },
  });
  const auditDataValidationId = engine.addCustomFormulaDataValidationRule(auditSheetId, {
    ranges: [{ start: { row: 5, col: 0 }, end: { row: 5, col: 0 } }],
    formula: `${auditFormula}<>\"\"`,
    invalidBehavior: "warn",
  });
  expect(auditConditionalFormatId).not.toBeNull();
  expect(auditDataValidationId).not.toBeNull();

  expect(engine.setCellInput(auditSheetId, 0, 7, "Label")).toEqual({ ok: true });
  expect(engine.setCellInput(auditSheetId, 0, 8, "Derived")).toEqual({ ok: true });
  expect(engine.setCellInput(auditSheetId, 1, 7, "row")).toEqual({ ok: true });
  const table = engine.createTableFromRange(auditSheetId, {
    topLeft: { row: 0, col: 7 },
    bottomRight: { row: 2, col: 8 },
  }, { name: "InsertCutOwners" });
  if (!table) throw new Error("Expected the durable-owner table fixture to be created.");
  expect(engine.setCellInput(auditSheetId, 1, 8, auditFormula)).toEqual({ ok: true });
  expect(engine.getTable(table.id)?.columns[1]?.calculatedFormula).toBe(auditFormula);

  const pivotSourceId = `insert-cut-${testCase.scope}-${testCase.shift}`;
  expect(engine.addPivotSource(createPivotRangeSource({
    id: pivotSourceId,
    sheetId: sourceSheetId,
    range: INSERT_CUT_SOURCE_RANGE,
  }))).not.toBeNull();

  const chartObject = engine.createChartSheetObject(auditSheetId, {
    anchor: { cell: { row: 7, col: 7 } },
    chart: {
      type: "column",
      source: {
        kind: "range",
        orientation: "columns",
        sheetId: sourceSheetId,
        range: INSERT_CUT_SOURCE_RANGE,
      },
      categorySource: {
        sheetId: targetSheetId,
        range: {
          start: INSERT_CUT_TARGET_RANGE.start,
          end: { row: INSERT_CUT_TARGET_RANGE.end.row, col: INSERT_CUT_TARGET_RANGE.start.col },
        },
      },
    },
  });
  if (!chartObject) throw new Error("Expected the durable-owner chart fixture to be created.");

  expect(engine.setCellInput(auditSheetId, 7, 0, "Jump to source"))
    .toEqual({ ok: true });
  expect(engine.setCellHyperlink(auditSheetId, 7, 0, {
    kind: "range",
    sheetId: sourceSheetId,
    range: INSERT_CUT_SOURCE_RANGE,
  })).toBe(true);

  const baselineDocument = engine.createDocumentSnapshot();
  return {
    auditConditionalFormatId: auditConditionalFormatId!,
    auditDataValidationId: auditDataValidationId!,
    auditSheetId,
    baselineDocument,
    case: testCase,
    chartObjectId: chartObject.id,
    engine,
    laneConditionalFormatId: laneConditionalFormatId!,
    laneDataValidationId: laneDataValidationId!,
    pivotSourceId,
    session,
    sourceConditionalFormatId: sourceConditionalFormatId!,
    sourceDataValidationId: sourceDataValidationId!,
    sourceFormula,
    sourceSheetId,
    tableId: table.id,
    targetSheetId,
  };
}

export function prepareInsertCut(harness: InsertCutHarness): void {
  harness.session.sheets.setActiveSheet(harness.sourceSheetId);
  harness.session.selection.setRange(
    INSERT_CUT_SOURCE_RANGE.start,
    INSERT_CUT_SOURCE_RANGE.end,
  );
  harness.session.clipboard.cut();
  expect(harness.session.clipboard.getPayload()).toMatchObject({
    clipboardMode: "cut",
    clipboard: {
      sourceSheetId: harness.sourceSheetId,
      bounds: {
        topLeft: INSERT_CUT_SOURCE_RANGE.start,
        bottomRight: INSERT_CUT_SOURCE_RANGE.end,
      },
    },
  });
  harness.session.sheets.setActiveSheet(harness.targetSheetId);
  harness.session.selection.setActiveCell(INSERT_CUT_TARGET_RANGE.start);
}

export function expectRichSourceAtTarget(harness: InsertCutHarness): void {
  expect(harness.engine.getCellData(harness.targetSheetId, 4, 4)).toMatchObject({
    input: "Source",
    format: {
      align: "center",
      bgColor: "#dbeafe",
      bold: true,
      textColor: "#1e3a8a",
    },
    hyperlink: {
      kind: "external",
      target: "https://example.test/source",
      tooltip: "source link",
    },
    note: { author: "Ada", text: "Source note" },
    commentThread: SOURCE_COMMENT_THREAD,
  });
  expect(harness.engine.getCellData(harness.targetSheetId, 4, 5)).toMatchObject({
    input: expectedMovedSourceFormula(harness),
    format: { displayFormat: "0.00", italic: true },
  });
  expect(harness.engine.getCellData(harness.targetSheetId, 5, 4)).toMatchObject({
    input: "10",
    format: { underline: true },
  });
  expect(harness.engine.getCellData(harness.targetSheetId, 5, 5)).toMatchObject({
    input: "20",
    format: { wrapStyle: "wrap" },
  });
  expect(getCellBorderStyle(
    harness.engine.getSheet(harness.targetSheetId)?.borderEdges,
    4,
    4,
    "top",
  )).toMatchObject(SOURCE_BORDER_STYLE);
  expect(findConditionalFormat(
    harness.engine,
    harness.targetSheetId,
    (rule) => rule.condition.type === "text"
      && rule.condition.value === "Source",
  )?.ranges).toEqual([INSERT_CUT_TARGET_RANGE]);
  expect(findDataValidation(
    harness.engine,
    harness.targetSheetId,
    (rule) => rule.condition.kind === "list"
      && rule.condition.source.kind === "literal"
      && rule.condition.source.values.includes("Source"),
  )?.ranges).toEqual([INSERT_CUT_TARGET_RANGE]);
}

export function expectShiftedLane(harness: InsertCutHarness): void {
  const shifted = shiftedTargetRange(harness.case.shift);
  const tail = twiceShiftedTargetRange(harness.case.shift).start;
  expect(harness.engine.getCellData(
    harness.targetSheetId,
    shifted.start.row,
    shifted.start.col,
  )).toMatchObject({
    input: "Lane",
    format: { bgColor: "#dcfce7", italic: true, textColor: "#14532d" },
    hyperlink: { kind: "external", target: "https://example.test/lane" },
    note: { author: "Grace", text: "Shifted lane note" },
  });
  expect(harness.engine.getCellData(harness.targetSheetId, tail.row, tail.col)?.input)
    .toBe("Lane tail");
  expect(getCellBorderStyle(
    harness.engine.getSheet(harness.targetSheetId)?.borderEdges,
    shifted.start.row,
    shifted.start.col,
    "top",
  )).toMatchObject(LANE_BORDER_STYLE);
  expect(harness.engine.getSheet(harness.targetSheetId)?.conditionalFormats
    ?.find((rule) => rule.id === harness.laneConditionalFormatId)?.ranges)
    .toEqual([shifted]);
  expect(harness.engine.getDataValidationRules(harness.targetSheetId)
    .find((rule) => rule.id === harness.laneDataValidationId)?.ranges)
    .toEqual([shifted]);
}

export function expectSourceCleared(harness: InsertCutHarness): void {
  for (let row = INSERT_CUT_SOURCE_RANGE.start.row;
    row <= INSERT_CUT_SOURCE_RANGE.end.row;
    row += 1) {
    for (let col = INSERT_CUT_SOURCE_RANGE.start.col;
      col <= INSERT_CUT_SOURCE_RANGE.end.col;
      col += 1) {
      expect(harness.engine.getCellData(harness.sourceSheetId, row, col)).toBeUndefined();
    }
  }
  expect(getCellBorderStyle(
    harness.engine.getSheet(harness.sourceSheetId)?.borderEdges,
    INSERT_CUT_SOURCE_RANGE.start.row,
    INSERT_CUT_SOURCE_RANGE.start.col,
    "top",
  )).toBeUndefined();
  const sourceRule = harness.engine.getSheet(harness.sourceSheetId)?.conditionalFormats
    ?.find((rule) => rule.id === harness.sourceConditionalFormatId);
  expect(sourceRule?.ranges.some((range) => rangeContainsCoord(
    range,
    INSERT_CUT_SOURCE_RANGE.start,
  )) ?? false).toBe(false);
  const sourceValidation = harness.engine.getDataValidationRules(harness.sourceSheetId)
    .find((rule) => rule.id === harness.sourceDataValidationId);
  expect(sourceValidation?.ranges.some((range) => rangeContainsCoord(
    range,
    INSERT_CUT_SOURCE_RANGE.start,
  )) ?? false).toBe(false);
}

function findConditionalFormat(
  engine: SpreadsheetEngine,
  sheetId: string,
  predicate: (rule: ConditionalFormatRule) => boolean,
): ConditionalFormatRule | undefined {
  return engine.createDocumentSnapshot().sheets[sheetId]?.conditionalFormats?.find(predicate);
}

function findDataValidation(
  engine: SpreadsheetEngine,
  sheetId: string,
  predicate: (rule: DataValidationRule) => boolean,
): DataValidationRule | undefined {
  return engine.getDataValidationRules(sheetId).find(predicate);
}

function shiftRange(range: CellRange, shift: InsertCutShift, multiplier: number): CellRange {
  const rowDelta = shift === "down" ? 2 * multiplier : 0;
  const colDelta = shift === "right" ? 2 * multiplier : 0;
  return {
    start: {
      row: range.start.row + rowDelta,
      col: range.start.col + colDelta,
    },
    end: {
      row: range.end.row + rowDelta,
      col: range.end.col + colDelta,
    },
  };
}

function shiftedTargetLabel(shift: InsertCutShift): string {
  return shift === "down" ? "E7" : "G5";
}

function rangeContainsCoord(range: CellRange, coord: CellCoord): boolean {
  const top = Math.min(range.start.row, range.end.row);
  const bottom = Math.max(range.start.row, range.end.row);
  const left = Math.min(range.start.col, range.end.col);
  const right = Math.max(range.start.col, range.end.col);
  return coord.row >= top
    && coord.row <= bottom
    && coord.col >= left
    && coord.col <= right;
}

function sheetName(engine: SpreadsheetEngine, sheetId: string): string {
  const name = engine.getSheet(sheetId)?.name;
  if (!name) throw new Error(`Expected sheet ${sheetId} to exist.`);
  return name;
}
