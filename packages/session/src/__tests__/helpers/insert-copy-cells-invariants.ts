import { createBorderEdgeKey, getCellBorderStyle } from "@msheet/core/borders";
import type {
  CellCommentThread,
  CellCoord,
  CellData,
  CellRange,
  ConditionalFormatRule,
  DataValidationRule,
} from "@msheet/core/types";
import {
  SpreadsheetEngine,
  type DocumentSnapshot,
} from "@msheet/workbook";
import { expect } from "vitest";
import { SpreadsheetSession } from "../../SpreadsheetSession";
import { expectCopiedCommentThread } from "./copied-comment-thread";

export type InsertCopyScope = "same-sheet" | "cross-sheet";
export type InsertCopyShift = "down" | "right";

export interface InsertCopyCase {
  scope: InsertCopyScope;
  shift: InsertCopyShift;
}

export const INSERT_COPY_CASES: readonly InsertCopyCase[] = [
  { scope: "same-sheet", shift: "down" },
  { scope: "same-sheet", shift: "right" },
  { scope: "cross-sheet", shift: "down" },
  { scope: "cross-sheet", shift: "right" },
];

export const INSERT_COPY_SOURCE_RANGE: CellRange = {
  start: { row: 1, col: 0 },
  end: { row: 2, col: 1 },
};

export const INSERT_COPY_TARGET_RANGE: CellRange = {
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

export const COPY_COMMENT_THREAD: CellCommentThread = {
  persons: [{
    id: "41111111-1111-4111-8111-111111111111",
    displayName: "Copy Author",
    userId: "copy-author@example.test",
  }],
  comments: [{
    id: "42222222-2222-4222-8222-222222222222",
    personId: "41111111-1111-4111-8111-111111111111",
    createdAt: "2026-08-22T11:00:00.000Z",
    text: "Copy this rich cell",
    mentions: [{
      id: "43333333-3333-4333-8333-333333333333",
      personId: "41111111-1111-4111-8111-111111111111",
      startIndex: 0,
      length: 4,
    }],
  }],
};

interface SourceSnapshot {
  cells: Array<{ coord: CellCoord; data: CellData | undefined }>;
  border: ReturnType<typeof getCellBorderStyle>;
  conditionalFormat: Omit<ConditionalFormatRule, "priority"> | undefined;
  dataValidation: DataValidationRule | undefined;
}

export interface InsertCopyHarness {
  baselineDocument: DocumentSnapshot;
  case: InsertCopyCase;
  engine: SpreadsheetEngine;
  laneConditionalFormatId: string;
  laneDataValidationId: string;
  session: SpreadsheetSession;
  sourceConditionalFormatId: string;
  sourceDataValidationId: string;
  sourceSheetId: string;
  sourceSnapshot: SourceSnapshot;
  targetSheetId: string;
}

export function shiftedCopyTargetRange(shift: InsertCopyShift): CellRange {
  return shiftRange(INSERT_COPY_TARGET_RANGE, shift, 1);
}

export function twiceShiftedCopyTargetRange(shift: InsertCopyShift): CellRange {
  return shiftRange(INSERT_COPY_TARGET_RANGE, shift, 2);
}

export function createInsertCopyHarness(
  testCase: InsertCopyCase,
): InsertCopyHarness {
  const engine = new SpreadsheetEngine({ cols: 14, persistence: null, rows: 14 });
  const sourceSheetId = engine.getState().sheetOrder[0]!;
  expect(engine.renameSheet(sourceSheetId, "CopySource")).toBe(true);
  const targetSheetId = testCase.scope === "same-sheet"
    ? sourceSheetId
    : engine.addSheet();
  if (testCase.scope === "cross-sheet") {
    expect(engine.renameSheet(targetSheetId, "CopyTarget")).toBe(true);
  }
  const session = new SpreadsheetSession(engine);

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
      kind: "range",
      sheetId: sourceSheetId,
      range: INSERT_COPY_SOURCE_RANGE,
      tooltip: "source range link",
    },
    note: { author: "Ada", text: "Source copy note" },
    commentThread: COPY_COMMENT_THREAD,
  }, {
    kind: "input",
    sheetId: sourceSheetId,
    row: 1,
    col: 1,
    input: "=A2&\"-copy\"",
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
    ranges: [INSERT_COPY_SOURCE_RANGE],
    condition: { type: "text", operator: "contains", value: "Source" },
    format: { bgColor: "#eff6ff", bold: true },
  });
  const sourceDataValidationId = engine.addListDataValidationRule(sourceSheetId, {
    ranges: [INSERT_COPY_SOURCE_RANGE],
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
    hyperlink: { kind: "external", target: "https://example.test/copy-lane" },
    note: { author: "Grace", text: "Shifted copy lane note" },
  }, {
    kind: "input",
    sheetId: targetSheetId,
    row: 4,
    col: 5,
    input: "Lane peer",
  }])).toEqual({ ok: true });
  const laneTail = shiftedCopyTargetRange(testCase.shift).start;
  expect(engine.setCellInput(targetSheetId, laneTail.row, laneTail.col, "Lane tail"))
    .toEqual({ ok: true });
  expect(engine.patchBorderEdges(targetSheetId, [{
    key: createBorderEdgeKey("horizontal", 4, 4),
    owner: "end",
    style: LANE_BORDER_STYLE,
  }])).toEqual({ ok: true });
  const laneConditionalFormatId = engine.addConditionalFormatRule(targetSheetId, {
    ranges: [INSERT_COPY_TARGET_RANGE],
    condition: { type: "text", operator: "contains", value: "Lane" },
    format: { textColor: "#166534" },
  });
  const laneDataValidationId = engine.addListDataValidationRule(targetSheetId, {
    ranges: [INSERT_COPY_TARGET_RANGE],
    values: ["Lane", "Lane peer"],
    allowBlank: true,
    invalidBehavior: "warn",
  });
  expect(laneConditionalFormatId).not.toBeNull();
  expect(laneDataValidationId).not.toBeNull();

  const sourceSnapshot = captureSourceSnapshot(
    engine,
    sourceSheetId,
    sourceConditionalFormatId!,
    sourceDataValidationId!,
  );
  const baselineDocument = engine.createDocumentSnapshot();
  return {
    baselineDocument,
    case: testCase,
    engine,
    laneConditionalFormatId: laneConditionalFormatId!,
    laneDataValidationId: laneDataValidationId!,
    session,
    sourceConditionalFormatId: sourceConditionalFormatId!,
    sourceDataValidationId: sourceDataValidationId!,
    sourceSheetId,
    sourceSnapshot,
    targetSheetId,
  };
}

export function prepareInsertCopy(harness: InsertCopyHarness): void {
  harness.session.sheets.setActiveSheet(harness.sourceSheetId);
  harness.session.selection.setRange(
    INSERT_COPY_SOURCE_RANGE.start,
    INSERT_COPY_SOURCE_RANGE.end,
  );
  harness.session.clipboard.copy();
  expect(harness.session.clipboard.getPayload()).toMatchObject({
    clipboardMode: "copy",
    clipboard: {
      sourceSheetId: harness.sourceSheetId,
      bounds: {
        topLeft: INSERT_COPY_SOURCE_RANGE.start,
        bottomRight: INSERT_COPY_SOURCE_RANGE.end,
      },
    },
  });
  harness.session.sheets.setActiveSheet(harness.targetSheetId);
  harness.session.selection.setActiveCell(INSERT_COPY_TARGET_RANGE.start);
}

export function expectCopiedSourceAtTarget(harness: InsertCopyHarness): void {
  const copiedCell = harness.engine.getCellData(harness.targetSheetId, 4, 4);
  expect(copiedCell).toMatchObject({
    input: "Source",
    format: {
      align: "center",
      bgColor: "#dbeafe",
      bold: true,
      textColor: "#1e3a8a",
    },
    hyperlink: {
      kind: "range",
      sheetId: harness.sourceSheetId,
      range: INSERT_COPY_SOURCE_RANGE,
      tooltip: "source range link",
    },
    note: { author: "Ada", text: "Source copy note" },
  });
  expectCopiedCommentThread(copiedCell?.commentThread, COPY_COMMENT_THREAD);
  expect(harness.engine.getCellData(harness.targetSheetId, 4, 5)).toMatchObject({
    input: "=E5&\"-copy\"",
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
    (rule) => rule.condition.type === "text" && rule.condition.value === "Source",
    INSERT_COPY_TARGET_RANGE.start,
  )?.ranges).toEqual([INSERT_COPY_TARGET_RANGE]);
  expect(findDataValidation(
    harness.engine,
    harness.targetSheetId,
    (rule) => rule.condition.kind === "list"
      && rule.condition.source.kind === "literal"
      && rule.condition.source.values.includes("Source"),
    INSERT_COPY_TARGET_RANGE.start,
  )?.ranges).toEqual([INSERT_COPY_TARGET_RANGE]);
}

export function expectCopySourcePreserved(harness: InsertCopyHarness): void {
  expect(captureSourceSnapshot(
    harness.engine,
    harness.sourceSheetId,
    harness.sourceConditionalFormatId,
    harness.sourceDataValidationId,
  )).toEqual(harness.sourceSnapshot);
}

export function expectShiftedCopyLane(harness: InsertCopyHarness): void {
  const shifted = shiftedCopyTargetRange(harness.case.shift);
  const tail = twiceShiftedCopyTargetRange(harness.case.shift).start;
  expect(harness.engine.getCellData(
    harness.targetSheetId,
    shifted.start.row,
    shifted.start.col,
  )).toMatchObject({
    input: "Lane",
    format: { bgColor: "#dcfce7", italic: true, textColor: "#14532d" },
    hyperlink: { kind: "external", target: "https://example.test/copy-lane" },
    note: { author: "Grace", text: "Shifted copy lane note" },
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

function captureSourceSnapshot(
  engine: SpreadsheetEngine,
  sheetId: string,
  conditionalFormatId: string,
  dataValidationId: string,
): SourceSnapshot {
  const cells: SourceSnapshot["cells"] = [];
  for (let row = INSERT_COPY_SOURCE_RANGE.start.row;
    row <= INSERT_COPY_SOURCE_RANGE.end.row;
    row += 1) {
    for (let col = INSERT_COPY_SOURCE_RANGE.start.col;
      col <= INSERT_COPY_SOURCE_RANGE.end.col;
      col += 1) {
      cells.push({
        coord: { row, col },
        data: engine.createCellSnapshot(sheetId, row, col),
      });
    }
  }
  const conditionalFormat = engine.createDocumentSnapshot().sheets[sheetId]?.conditionalFormats
    ?.find((rule) => rule.id === conditionalFormatId);
  const normalizedConditionalFormat = conditionalFormat
    ? (({ priority: _priority, ...rule }) => rule)(conditionalFormat)
    : undefined;
  return {
    cells,
    border: getCellBorderStyle(
      engine.getSheet(sheetId)?.borderEdges,
      INSERT_COPY_SOURCE_RANGE.start.row,
      INSERT_COPY_SOURCE_RANGE.start.col,
      "top",
    ),
    conditionalFormat: normalizedConditionalFormat,
    dataValidation: engine.getDataValidationRules(sheetId)
      .find((rule) => rule.id === dataValidationId),
  };
}

function findConditionalFormat(
  engine: SpreadsheetEngine,
  sheetId: string,
  predicate: (rule: ConditionalFormatRule) => boolean,
  coord?: CellCoord,
): ConditionalFormatRule | undefined {
  return engine.createDocumentSnapshot().sheets[sheetId]?.conditionalFormats?.find(
    (rule) => predicate(rule) && (!coord || rule.ranges.some((range) => (
      rangeContainsCoord(range, coord)
    ))),
  );
}

function findDataValidation(
  engine: SpreadsheetEngine,
  sheetId: string,
  predicate: (rule: DataValidationRule) => boolean,
  coord?: CellCoord,
): DataValidationRule | undefined {
  return engine.getDataValidationRules(sheetId).find(
    (rule) => predicate(rule) && (!coord || rule.ranges.some((range) => (
      rangeContainsCoord(range, coord)
    ))),
  );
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

function shiftRange(
  range: CellRange,
  shift: InsertCopyShift,
  multiplier: number,
): CellRange {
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
