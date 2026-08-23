import { createBorderEdgeKey } from "@msheet/core/borders";
import { SpreadsheetSession } from "@msheet/session";
import {
  normalizeCellCommentThread,
  SpreadsheetEngine,
} from "@msheet/workbook";
import { describe, expect, it } from "vitest";
import { parseNativeWorkbook, serializeNativeWorkbook } from "../index";

const THREAD = normalizeCellCommentThread({
  persons: [{
    id: "11111111-1111-4111-8111-111111111111",
    displayName: "Ada",
    userId: "ada@example.com",
  }],
  comments: [{
    id: "aaaaaaaa-aaaa-4aaa-8aaa-aaaaaaaaaaaa",
    personId: "11111111-1111-4111-8111-111111111111",
    createdAt: "2026-08-21T09:00:00.000Z",
    text: "Moved review comment",
  }],
});

if (!THREAD) throw new Error("Expected a valid deterministic comment thread fixture.");

function createHarness(): {
  engine: SpreadsheetEngine;
  session: SpreadsheetSession;
  sheetId: string;
} {
  const engine = new SpreadsheetEngine({
    cols: 14,
    persistence: null,
    rows: 24,
  });
  const session = new SpreadsheetSession(engine);
  return { engine, session, sheetId: session.getState().activeSheetId };
}

function attachCellMetadata(
  engine: SpreadsheetEngine,
  sheetId: string,
  row: number,
  col: number,
  metadata: {
    note?: { author: string; text: string };
    thread?: typeof THREAD;
  },
): void {
  const cell = engine.getCellData(sheetId, row, col);
  if (!cell) throw new Error(`Expected a cell at ${row},${col}.`);
  const result = engine.writeCells([{
    kind: "input",
    sheetId,
    row,
    col,
    input: cell.input,
    format: cell.format,
    note: metadata.note ?? null,
    commentThread: metadata.thread ?? null,
  }]);
  if (!result.ok) throw new Error("Expected cell metadata to be written.");
}

function applyRedBorder(
  engine: SpreadsheetEngine,
  sheetId: string,
  row: number,
  col: number,
): void {
  engine.patchBorderEdges(sheetId, [{
    key: createBorderEdgeKey("horizontal", row, col),
    owner: "end",
    style: { color: "#dc2626", lineStyle: "solid", width: 3 },
  }]);
}

function createCopyPasteDocument(): SpreadsheetEngine {
  const { engine, session, sheetId } = createHarness();
  engine.setCellInput(sheetId, 0, 0, "4");
  engine.setCellInput(sheetId, 0, 1, "=A1*2");
  engine.setCellInput(sheetId, 1, 0, "Allowed");
  engine.setCellInput(sheetId, 1, 1, "Review");
  engine.formatCells(sheetId, [{ row: 0, col: 1 }], {
    bgColor: "#d1fae5",
    bold: true,
    textColor: "#14532d",
  });
  applyRedBorder(engine, sheetId, 0, 1);
  engine.addListDataValidationRule(sheetId, {
    allowBlank: false,
    invalidBehavior: "reject",
    ranges: [{ start: { row: 1, col: 0 }, end: { row: 1, col: 0 } }],
    source: { kind: "literal", values: ["Allowed"] },
  });
  engine.setCellHyperlink(sheetId, 1, 1, {
    kind: "external",
    target: "https://example.com/review",
    tooltip: "Open review",
  });
  attachCellMetadata(engine, sheetId, 1, 0, {
    note: { author: "Ada", text: "Copied note" },
  });

  session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 1 });
  session.clipboard.copy();
  session.selection.setActiveCell({ row: 3, col: 3 });
  expect(session.clipboard.paste()).toEqual({ ok: true });
  expect(engine.getCellData(sheetId, 3, 4)?.input).toBe("=D4*2");
  expect(engine.getCellData(sheetId, 4, 3)?.note).toEqual({
    author: "Ada",
    text: "Copied note",
  });
  expect(engine.getCellData(sheetId, 4, 4)?.hyperlink).toMatchObject({
    target: "https://example.com/review",
  });
  expect(engine.getDataValidationRule(sheetId, { row: 4, col: 3 })?.condition)
    .toMatchObject({ kind: "list", source: { kind: "literal", values: ["Allowed"] } });
  return engine;
}

function createCutPasteDocument(): SpreadsheetEngine {
  const { engine, session, sheetId } = createHarness();
  engine.setCellInput(sheetId, 0, 0, "100");
  engine.setCellInput(sheetId, 5, 0, "7");
  engine.setCellInput(sheetId, 5, 1, "=A6+$A$1");
  engine.formatCells(sheetId, [{ row: 5, col: 1 }], {
    bgColor: "#dbeafe",
    italic: true,
  });
  engine.setCellHyperlink(sheetId, 5, 1, {
    kind: "external",
    target: "mailto:review@example.com",
  });
  engine.addNumericDataValidationRule(sheetId, {
    allowBlank: false,
    mode: "wholeNumber",
    operand: 1,
    operand2: 10,
    operator: "between",
    ranges: [{ start: { row: 5, col: 0 }, end: { row: 5, col: 0 } }],
  });
  attachCellMetadata(engine, sheetId, 5, 1, { thread: THREAD });

  session.selection.setRange({ row: 5, col: 0 }, { row: 5, col: 1 });
  session.clipboard.cut();
  session.selection.setActiveCell({ row: 5, col: 5 });
  expect(session.clipboard.paste()).toEqual({ ok: true });
  expect(engine.getCellData(sheetId, 5, 0)).toBeUndefined();
  expect(engine.getCellData(sheetId, 5, 1)).toBeUndefined();
  expect(engine.getCellData(sheetId, 5, 6)?.input).toBe("=F6+$A$1");
  expect(engine.getCellData(sheetId, 5, 6)?.commentThread).toEqual(THREAD);
  expect(engine.getDataValidationRule(sheetId, { row: 5, col: 5 })?.condition)
    .toMatchObject({ kind: "number", mode: "wholeNumber", operator: "between" });
  return engine;
}

function createFillDocument(): SpreadsheetEngine {
  const { engine, session, sheetId } = createHarness();
  ["3", "4", "5"].forEach((input, offset) => {
    engine.setCellInput(sheetId, 8 + offset, 1, input);
  });
  engine.setCellInput(sheetId, 8, 0, "=B9*2");
  engine.formatCells(sheetId, [{ row: 8, col: 0 }], {
    bgColor: "#fef3c7",
    bold: true,
  });
  applyRedBorder(engine, sheetId, 8, 0);
  session.selection.setRange({ row: 8, col: 0 }, { row: 10, col: 0 });
  expect(session.fill.execute({ kind: "fillSelection", direction: "down" })).toBe(true);

  engine.setCellInput(sheetId, 8, 3, "TRUE");
  engine.addBooleanDataValidationRule(sheetId, {
    allowBlank: true,
    invalidBehavior: "reject",
    presentation: { kind: "checkbox" },
    ranges: [{ start: { row: 8, col: 3 }, end: { row: 8, col: 3 } }],
  });
  session.selection.setRange({ row: 8, col: 3 }, { row: 10, col: 3 });
  expect(session.fill.execute({ kind: "fillSelection", direction: "down" })).toBe(true);

  expect(engine.getCellData(sheetId, 9, 0)?.input).toBe("=B10*2");
  expect(engine.getCellData(sheetId, 10, 0)?.input).toBe("=B11*2");
  expect(engine.getCellData(sheetId, 10, 0)?.format).toMatchObject({
    bgColor: "#fef3c7",
    bold: true,
  });
  expect(engine.getDataValidationRule(sheetId, { row: 10, col: 3 })?.presentation)
    .toEqual({ kind: "checkbox" });
  return engine;
}

function createSortDocument(): SpreadsheetEngine {
  const { engine, session, sheetId } = createHarness();
  [
    ["Name", "Qty", "Amount"],
    ["Bravo", "2", "=B2*10"],
    ["Alpha", "1", "=B3*10"],
    ["Charlie", "3", "=B4*10"],
  ].forEach((inputs, row) => inputs.forEach((input, col) => {
    engine.setCellInput(sheetId, row, col, input);
  }));
  engine.formatCells(sheetId, [{ row: 2, col: 2 }], {
    bgColor: "#ede9fe",
    textColor: "#5b21b6",
  });
  engine.setCellHyperlink(sheetId, 2, 0, {
    kind: "external",
    target: "https://example.com/alpha",
  });
  attachCellMetadata(engine, sheetId, 2, 0, {
    note: { author: "Lin", text: "Alpha row" },
  });
  engine.addListDataValidationRule(sheetId, {
    ranges: [{ start: { row: 1, col: 0 }, end: { row: 3, col: 0 } }],
    source: { kind: "literal", values: ["Alpha", "Bravo", "Charlie"] },
  });
  const table = engine.createTableFromRange(sheetId, {
    topLeft: { row: 0, col: 0 },
    bottomRight: { row: 3, col: 2 },
  }, { name: "MutationTable" });
  if (!table) throw new Error("Expected the mutation table fixture.");
  const target = { kind: "table" as const, sheetId, tableId: table.id };
  expect(session.filters.setFilterTargetColumnCriterion(
    target,
    0,
    { type: "notEquals", value: "Charlie" },
  )).toBe(true);
  expect(session.filters.sortFilterTargetByColumn(target, 0, "asc")).toBe(true);

  expect(engine.getCellData(sheetId, 1, 0)?.input).toBe("Alpha");
  expect(engine.getCellData(sheetId, 1, 2)?.input).toBe("=B2*10");
  expect(engine.getCellData(sheetId, 1, 0)?.note).toEqual({
    author: "Lin",
    text: "Alpha row",
  });
  expect(engine.getTable(table.id)?.filter).toEqual({
    criteria: { 0: { type: "notEquals", value: "Charlie" } },
    sort: { kind: "value", col: 0, order: "asc" },
  });
  return engine;
}

function createCellShiftDocument(): SpreadsheetEngine {
  const { engine, session, sheetId } = createHarness();
  engine.setCellInput(sheetId, 0, 0, "10");
  engine.setCellInput(sheetId, 0, 3, "=A1*2");
  engine.setCellInput(sheetId, 1, 0, "Shifted");
  engine.formatCells(sheetId, [{ row: 1, col: 0 }], {
    bgColor: "#fee2e2",
    bold: true,
  });
  applyRedBorder(engine, sheetId, 1, 0);
  engine.setCellHyperlink(sheetId, 1, 0, {
    kind: "external",
    target: "https://example.com/shifted",
  });
  attachCellMetadata(engine, sheetId, 1, 0, {
    note: { author: "Grace", text: "Shift this cell" },
  });
  engine.addListDataValidationRule(sheetId, {
    ranges: [{ start: { row: 1, col: 0 }, end: { row: 1, col: 1 } }],
    source: { kind: "literal", values: ["Shifted"] },
  });

  [
    ["Status", "Qty", "Amount"],
    ["Open", "2", "20"],
    ["Closed", "3", "30"],
  ].forEach((inputs, offset) => inputs.forEach((input, col) => {
    engine.setCellInput(sheetId, 4 + offset, col, input);
  }));
  const table = engine.createTableFromRange(sheetId, {
    topLeft: { row: 4, col: 0 },
    bottomRight: { row: 6, col: 2 },
  }, { name: "ShiftTable" });
  if (!table) throw new Error("Expected the shifted table fixture.");
  expect(engine.setFilterTargetColumnCriterion(
    { kind: "table", sheetId, tableId: table.id },
    0,
    { type: "equals", value: "Open" },
  )).toBe(true);
  expect(engine.mergeRange(sheetId, {
    topLeft: { row: 9, col: 0 },
    bottomRight: { row: 9, col: 1 },
  })).toMatchObject({ ok: true, changed: true });

  session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 2 });
  expect(session.structural.insertCells("down")).toBe(true);
  expect(engine.getCellData(sheetId, 0, 0)).toBeUndefined();
  expect(engine.getCellData(sheetId, 0, 3)?.input).toBe("=A2*2");
  expect(engine.getCellData(sheetId, 2, 0)?.input).toBe("Shifted");
  expect(engine.getCellData(sheetId, 2, 0)?.note).toEqual({
    author: "Grace",
    text: "Shift this cell",
  });
  expect(engine.getTable(table.id)?.range).toEqual({
    start: { row: 5, col: 0 },
    end: { row: 7, col: 2 },
  });
  expect(engine.getMergeInfo(sheetId, { row: 10, col: 0 })?.region).toEqual({
    start: { row: 10, col: 0 },
    end: { row: 10, col: 1 },
  });
  return engine;
}

const MUTATED_DOCUMENTS = [
  ["copy/paste", createCopyPasteDocument],
  ["cut/paste", createCutPasteDocument],
  ["fill", createFillDocument],
  ["table sort/filter", createSortDocument],
  ["cell shift", createCellShiftDocument],
] as const;

describe("native workbook range-mutation boundary", () => {
  it.each(MUTATED_DOCUMENTS)(
    "preserves the complete post-%s document exactly",
    (_label, createDocument) => {
      const source = createDocument().createWorkbookDocument();
      const parsed = parseNativeWorkbook(serializeNativeWorkbook(source));

      expect(parsed.migratedFromVersion).toBeNull();
      expect(parsed.state).toEqual(source);
    },
  );
});
