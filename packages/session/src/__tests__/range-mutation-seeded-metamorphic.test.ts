import { normalizeBounds } from "@msheet/core/bounds";
import { createBorderEdgeKey, getCellBorderStyle } from "@msheet/core/borders";
import { coordToLabel } from "@msheet/core/cell-address";
import {
  createPivotRangeSource,
} from "@msheet/pivot";
import {
  SpreadsheetEngine,
} from "@msheet/workbook";
import {
  type PivotDefinition,
} from "@msheet/core/pivot-definition";
import { describe, expect, it } from "vitest";
import { SpreadsheetSession } from "../SpreadsheetSession";
import type {
  SpreadsheetPasteSpecialMode,
  SpreadsheetPasteSpecialOperation,
} from "../clipboard";
import {
  attachCellAnnotations,
  captureHistoryShape,
  captureRangeMutationSheet,
  RANGE_MUTATION_CASE_SEEDS,
  RANGE_MUTATION_THREAD,
  ReplayableRangeMutationCase,
  seedLabel,
} from "./helpers/range-mutation-metamorphic";
import { expectCopiedCommentThread } from "./helpers/copied-comment-thread";

const MUTATION_RANGE = {
  start: { row: 0, col: 0 },
  end: { row: 9, col: 8 },
} as const;

function createHarness(rows = 24, cols = 12) {
  const engine = new SpreadsheetEngine({ cols, persistence: null, rows });
  const session = new SpreadsheetSession(engine);
  return { engine, session, sheetId: session.getState().activeSheetId };
}

function captureDocument(
  engine: SpreadsheetEngine,
  session: SpreadsheetSession,
  sheetIds: readonly string[],
) {
  return {
    history: captureHistoryShape(session),
    sheets: sheetIds.map((sheetId) => ({
      sheetId,
      state: captureRangeMutationSheet(engine, sheetId, MUTATION_RANGE),
    })),
  };
}

function withoutHistory<T extends { history: unknown }>(snapshot: T): Omit<T, "history"> {
  const { history: _history, ...document } = snapshot;
  return document;
}

function writeRichSource(
  engine: SpreadsheetEngine,
  sheetId: string,
  seed: number,
): void {
  engine.setCellInput(sheetId, 1, 1, String(seed));
  engine.writeCells([{
    kind: "input",
    sheetId,
    row: 1,
    col: 2,
    input: "=B2*2",
    hyperlink: {
      kind: "external",
      target: `https://example.test/${seed}`,
      tooltip: "Seed link",
    },
  }]);
  engine.setCellInput(sheetId, 1, 5, "=C2");
  engine.formatCells(sheetId, [{ row: 1, col: 1 }, { row: 1, col: 2 }], {
    bgColor: "#fef3c7",
    bold: true,
  });
  engine.patchBorderEdges(sheetId, [{
    key: createBorderEdgeKey("horizontal", 1, 1),
    owner: "end",
    style: { color: "#dc2626", lineStyle: "dashed", width: 2 },
  }]);
  engine.addListDataValidationRule(sheetId, {
    allowBlank: false,
    invalidBehavior: "reject",
    ranges: [{ start: { row: 1, col: 1 }, end: { row: 1, col: 1 } }],
    source: { kind: "literal", values: [String(seed)] },
  });
  attachCellAnnotations(engine, sheetId, { row: 1, col: 1 }, {
    note: { author: "Ada", text: `seed:${seed}` },
    commentThread: RANGE_MUTATION_THREAD,
  });
}

describe("seeded SpreadsheetSession rich clipboard mutations", () => {
  for (const seed of RANGE_MUTATION_CASE_SEEDS.slice(0, 4)) {
    it(seedLabel(seed), () => {
      const generated = new ReplayableRangeMutationCase(seed);
      const crossSheet = generated.boolean();
      const cut = generated.boolean();
      const { engine, session, sheetId: sourceSheetId } = createHarness();
      engine.renameSheet(sourceSheetId, "Source Data");
      writeRichSource(engine, sourceSheetId, generated.integer(11, 97));

      const targetSheetId = crossSheet ? engine.addSheet() : sourceSheetId;
      if (crossSheet) engine.renameSheet(targetSheetId, "Target Data");
      const targetStart = crossSheet
        ? { row: generated.integer(4, 6), col: generated.integer(2, 3) }
        : { row: 1, col: 2 };
      if (crossSheet) {
        engine.setCellInput(targetSheetId, targetStart.row, targetStart.col, "previous");
        engine.setCellInput(targetSheetId, targetStart.row, targetStart.col + 1, "annotated target");
        attachCellAnnotations(engine, targetSheetId, {
          row: targetStart.row,
          col: targetStart.col + 1,
        }, {
          note: { author: "Destination", text: "must be cleared" },
          commentThread: RANGE_MUTATION_THREAD,
        });
      }

      session.sheets.setActiveSheet(sourceSheetId);
      session.selection.setRange({ row: 1, col: 1 }, { row: 1, col: 2 });
      if (cut) session.clipboard.cut();
      else session.clipboard.copy();

      const firstPayload = session.clipboard.getPayload()!;
      const payloadCell = firstPayload.clipboard.cells["0,0"]!;
      expect(payloadCell).toMatchObject({
        note: { author: "Ada" },
        commentThread: RANGE_MUTATION_THREAD,
      });
      payloadCell.note!.text = "mutated payload clone";
      payloadCell.commentThread!.persons[0]!.displayName = "mutated payload clone";
      payloadCell.commentThread!.comments[0]!.mentions![0]!.length = 1;
      expect(session.clipboard.getPayload()?.clipboard.cells["0,0"]).toMatchObject({
        note: { text: expect.stringMatching(/^seed:/) },
        commentThread: RANGE_MUTATION_THREAD,
      });
      expect(engine.getCellData(sourceSheetId, 1, 1)).toMatchObject({
        note: { text: expect.stringMatching(/^seed:/) },
        commentThread: RANGE_MUTATION_THREAD,
      });

      session.sheets.setActiveSheet(targetSheetId);
      session.selection.setActiveCell(targetStart);
      const before = captureDocument(engine, session, [sourceSheetId, targetSheetId]);
      expect(session.clipboard.paste()).toEqual({ ok: true });

      const formulaTarget = { row: targetStart.row, col: targetStart.col + 1 };
      const targetBase = engine.getCellData(targetSheetId, targetStart.row, targetStart.col);
      const targetFormula = engine.getCellData(
        targetSheetId,
        formulaTarget.row,
        formulaTarget.col,
      );
      expect(targetBase).toMatchObject({
        format: { bgColor: "#fef3c7", bold: true },
        note: { author: "Ada", text: expect.stringMatching(/^seed:/) },
        commentThread: RANGE_MUTATION_THREAD,
      });
      expect(targetFormula).toMatchObject({
        input: `=${coordToLabel(targetStart)}*2`,
        hyperlink: {
          kind: "external",
          target: expect.stringMatching(/^https:\/\/example\.test\//),
        },
      });
      expect(targetFormula?.note).toBeUndefined();
      expect(targetFormula?.commentThread).toBeUndefined();
      expect(engine.getDataValidationRule(targetSheetId, targetStart)?.condition)
        .toMatchObject({ kind: "list" });
      expect(getCellBorderStyle(
        engine.getSheet(targetSheetId)?.borderEdges,
        targetStart.row,
        targetStart.col,
        "top",
      )).toMatchObject({ color: "#dc2626", lineStyle: "dashed", width: 2 });
      expect(targetBase?.note).not.toBe(firstPayload.clipboard.cells["0,0"]?.note);
      expect(targetBase?.commentThread).not.toBe(
        firstPayload.clipboard.cells["0,0"]?.commentThread,
      );
      expect(targetBase?.commentThread?.persons[0]).not.toBe(
        firstPayload.clipboard.cells["0,0"]?.commentThread?.persons[0],
      );
      expect(targetBase?.commentThread?.comments[0]?.mentions?.[0]).not.toBe(
        firstPayload.clipboard.cells["0,0"]?.commentThread?.comments[0]?.mentions?.[0],
      );

      if (cut && crossSheet) {
        expect(engine.getCellData(sourceSheetId, 1, 1)).toBeUndefined();
        expect(engine.getCellData(sourceSheetId, 1, 2)).toBeUndefined();
        expect(engine.getCellData(sourceSheetId, 1, 5)?.input).toBe(
          `='Target Data'!${coordToLabel(formulaTarget)}`,
        );
      } else if (cut) {
        expect(engine.getCellData(sourceSheetId, 1, 1)).toBeUndefined();
        expect(engine.getCellData(sourceSheetId, 1, 2)).toMatchObject({
          note: { author: "Ada" },
          commentThread: RANGE_MUTATION_THREAD,
        });
      } else {
        expect(engine.getCellData(sourceSheetId, 1, 1)).toMatchObject({
          note: { author: "Ada" },
          commentThread: RANGE_MUTATION_THREAD,
        });
      }

      const after = captureDocument(engine, session, [sourceSheetId, targetSheetId]);
      expect(after.history.undo).toEqual(["snapshot"]);
      expect(after.history.redo).toEqual([]);
      session.undo();
      expect(withoutHistory(captureDocument(
        engine,
        session,
        [sourceSheetId, targetSheetId],
      ))).toEqual(withoutHistory(before));
      expect(captureHistoryShape(session)).toEqual({ redo: ["snapshot"], undo: [] });
      session.redo();
      expect(withoutHistory(captureDocument(
        engine,
        session,
        [sourceSheetId, targetSheetId],
      ))).toEqual(withoutHistory(after));
      expect(captureHistoryShape(session)).toEqual({ redo: [], undo: ["snapshot"] });
    });
  }
});

const PASTE_SPECIAL_MODES = [
  "values",
  "formula",
  "formats",
  "validation",
  "column-width",
] as const satisfies readonly SpreadsheetPasteSpecialMode[];

describe("seeded SpreadsheetSession paste-special modes", () => {
  RANGE_MUTATION_CASE_SEEDS.forEach((seed, index) => {
    it(`${seedLabel(seed)} mode=${PASTE_SPECIAL_MODES[index]}`, () => {
      const generated = new ReplayableRangeMutationCase(seed);
      const mode = PASTE_SPECIAL_MODES[index]!;
      const { engine, session, sheetId } = createHarness();
      const sourceValue = generated.integer(2, 9);
      engine.setCellInput(sheetId, 0, 0, String(sourceValue));
      engine.writeCells([{
        kind: "input",
        sheetId,
        row: 0,
        col: 1,
        input: "=A1*2",
        hyperlink: { kind: "external", target: "https://source.example.test" },
      }]);
      engine.formatCells(sheetId, [{ row: 0, col: 1 }], {
        bgColor: "#bfdbfe",
        bold: true,
      });
      engine.patchBorderEdges(sheetId, [{
        key: createBorderEdgeKey("vertical", 2, 0),
        owner: "start",
        style: { color: "#2563eb", lineStyle: "solid", width: 3 },
      }]);
      engine.addListDataValidationRule(sheetId, {
        ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
        source: { kind: "literal", values: [String(sourceValue)] },
        invalidBehavior: "reject",
      });
      engine.setColumnWidth(sheetId, 0, 173);

      const sourceCoord = mode === "formula" || mode === "formats"
        ? { row: 0, col: 1 }
        : { row: 0, col: 0 };
      session.selection.setActiveCell(sourceCoord);
      session.clipboard.copy();

      const target = { row: 4, col: 4 };
      engine.setCellInput(sheetId, target.row, target.col - 1, String(sourceValue + 1));
      engine.writeCells([{
        kind: "input",
        sheetId,
        row: target.row,
        col: target.col,
        input: "10",
        hyperlink: { kind: "external", target: "https://destination.example.test" },
      }]);
      engine.formatCells(sheetId, [target], { italic: true, textColor: "#166534" });
      engine.setColumnWidth(sheetId, target.col, 81);
      attachCellAnnotations(engine, sheetId, target, {
        note: { author: "Lin", text: "destination note" },
        commentThread: RANGE_MUTATION_THREAD,
      });
      session.selection.setActiveCell(target);

      const before = captureDocument(engine, session, [sheetId]);
      const operation: SpreadsheetPasteSpecialOperation = mode === "values" ? "add" : "none";
      expect(session.clipboard.pasteSpecial({
        mode,
        operation,
        skipBlanks: generated.boolean(),
        transpose: generated.boolean(),
      })).toEqual({ ok: true });

      const pasted = engine.getCellData(sheetId, target.row, target.col)!;
      if (mode === "values") {
        expect(pasted).toMatchObject({
          input: String(10 + sourceValue),
          format: { italic: true, textColor: "#166534" },
          hyperlink: { target: "https://destination.example.test" },
          note: { author: "Lin", text: "destination note" },
          commentThread: RANGE_MUTATION_THREAD,
        });
      } else if (mode === "formula") {
        expect(pasted).toMatchObject({
          input: `=${coordToLabel({ row: target.row, col: target.col - 1 })}*2`,
          format: { italic: true, textColor: "#166534" },
          hyperlink: { target: "https://destination.example.test" },
          note: { author: "Lin", text: "destination note" },
          commentThread: RANGE_MUTATION_THREAD,
        });
      } else if (mode === "formats") {
        expect(pasted).toMatchObject({
          input: "10",
          format: { bgColor: "#bfdbfe", bold: true },
          hyperlink: { target: "https://destination.example.test" },
          note: { author: "Lin", text: "destination note" },
          commentThread: RANGE_MUTATION_THREAD,
        });
        expect(getCellBorderStyle(
          engine.getSheet(sheetId)?.borderEdges,
          target.row,
          target.col,
          "right",
        )).toMatchObject({ color: "#2563eb", width: 3 });
      } else if (mode === "validation") {
        expect(pasted).toMatchObject({
          input: "10",
          format: { italic: true, textColor: "#166534" },
          hyperlink: { target: "https://destination.example.test" },
          note: { author: "Lin", text: "destination note" },
          commentThread: RANGE_MUTATION_THREAD,
        });
        expect(engine.getDataValidationRule(sheetId, target)?.condition)
          .toMatchObject({ kind: "list" });
      } else {
        expect(pasted).toMatchObject({
          input: "10",
          note: { author: "Lin", text: "destination note" },
          commentThread: RANGE_MUTATION_THREAD,
        });
        expect(engine.getSheet(sheetId)?.columnWidths[target.col]).toBe(173);
      }

      const after = captureDocument(engine, session, [sheetId]);
      expect(after.history.undo).toEqual(["snapshot"]);
      session.undo();
      expect(withoutHistory(captureDocument(engine, session, [sheetId])))
        .toEqual(withoutHistory(before));
      if (mode === "column-width") {
        expect(engine.getSheet(sheetId)?.columnWidths[target.col]).toBe(81);
      }
      session.redo();
      expect(withoutHistory(captureDocument(engine, session, [sheetId])))
        .toEqual(withoutHistory(after));
      if (mode === "column-width") {
        expect(engine.getSheet(sheetId)?.columnWidths[target.col]).toBe(173);
      }
    });
  });
});

describe("seeded SpreadsheetSession hidden and filtered range mutations", () => {
  for (const seed of RANGE_MUTATION_CASE_SEEDS.slice(0, 4)) {
    it(`${seedLabel(seed)} sort`, () => {
      const generated = new ReplayableRangeMutationCase(seed);
      const order = generated.boolean() ? "asc" : "desc";
      const { engine, session, sheetId } = createHarness();
      engine.setCellInput(sheetId, 0, 0, "Amount");
      const values = [3, 1, 4, 2];
      values.forEach((value, index) => {
        const row = index + 1;
        engine.setCellInput(sheetId, row, 0, String(value));
        engine.writeCells([{
          kind: "input",
          sheetId,
          row,
          col: 1,
          input: `row-${value}`,
          hyperlink: {
            kind: "external",
            target: `https://rows.example.test/${value}`,
          },
        }]);
        attachCellAnnotations(engine, sheetId, { row, col: 1 }, {
          note: { author: "Sort", text: `note-${value}` },
        });
      });
      expect(engine.hideRows(sheetId, 3)).toBe(true);
      expect(engine.applyRangeFilter(
        sheetId,
        normalizeBounds({
          start: { row: 0, col: 0 },
          end: { row: 4, col: 1 },
        }),
        { 0: { type: "greaterThanOrEqual", value: 3 } },
      )).toBe(true);
      expect(engine.getSheet(sheetId)?.filteredRows).toEqual({ 2: true, 4: true });

      const before = captureDocument(engine, session, [sheetId]);
      expect(session.filters.sortRangeByColumn(
        normalizeBounds({
          start: { row: 0, col: 0 },
          end: { row: 4, col: 1 },
        }),
        0,
        order,
      )).toBe(true);

      const sorted = order === "asc" ? [1, 2, 3, 4] : [4, 3, 2, 1];
      expect(Array.from({ length: 4 }, (_, index) => (
        engine.getCellData(sheetId, index + 1, 0)?.input
      ))).toEqual(sorted.map(String));
      expect(Array.from({ length: 4 }, (_, index) => (
        engine.getCellData(sheetId, index + 1, 1)?.note?.text
      ))).toEqual(sorted.map((value) => `note-${value}`));
      expect(Array.from({ length: 4 }, (_, index) => (
        engine.getCellData(sheetId, index + 1, 1)?.hyperlink
      ))).toEqual(sorted.map((value) => ({
        kind: "external",
        target: `https://rows.example.test/${value}`,
      })));
      expect(engine.getSheet(sheetId)?.hiddenRows).toEqual({ 3: true });
      expect(engine.getSheet(sheetId)?.filteredRows).toEqual(
        order === "asc" ? { 1: true, 2: true } : { 3: true, 4: true },
      );

      const after = captureDocument(engine, session, [sheetId]);
      expect(after.history).toEqual({ redo: [], undo: ["snapshot"] });
      session.undo();
      expect(withoutHistory(captureDocument(engine, session, [sheetId])))
        .toEqual(withoutHistory(before));
      session.redo();
      expect(withoutHistory(captureDocument(engine, session, [sheetId])))
        .toEqual(withoutHistory(after));
    });

    it(`${seedLabel(seed)} clear`, () => {
      const generated = new ReplayableRangeMutationCase(seed);
      const clearAll = generated.boolean();
      const { engine, session, sheetId } = createHarness();
      engine.setCellInput(sheetId, 0, 0, "Status");
      ["Open", "Closed", "Open", "Closed"].forEach((value, index) => {
        engine.setCellInput(sheetId, index + 1, 0, value);
      });
      engine.formatCells(
        sheetId,
        Array.from({ length: 4 }, (_, index) => ({ row: index + 1, col: 0 })),
        { bgColor: "#dcfce7", bold: true },
      );
      engine.patchBorderEdges(sheetId, [{
        key: createBorderEdgeKey("vertical", 0, 2),
        owner: "end",
        style: { color: "#16a34a", lineStyle: "solid", width: 2 },
      }]);
      expect(engine.hideRows(sheetId, 2)).toBe(true);
      expect(engine.applyRangeFilter(
        sheetId,
        normalizeBounds({
          start: { row: 0, col: 0 },
          end: { row: 4, col: 0 },
        }),
        { 0: { type: "equals", value: "Open" } },
      )).toBe(true);
      expect(engine.getSheet(sheetId)?.filteredRows).toEqual({ 2: true, 4: true });
      session.selection.setRange({ row: 1, col: 0 }, { row: 4, col: 0 });

      const before = captureDocument(engine, session, [sheetId]);
      const result = clearAll
        ? session.toolbar.clearSelectedAll()
        : session.toolbar.clearSelection();
      expect(result).toEqual({ ok: true });
      expect(Array.from({ length: 4 }, (_, index) => (
        engine.getCellData(sheetId, index + 1, 0)?.input ?? ""
      ))).toEqual(["", "", "", ""]);
      expect(engine.getSheet(sheetId)?.hiddenRows).toEqual({ 2: true });
      expect(engine.getSheet(sheetId)?.filteredRows).toEqual({
        1: true,
        2: true,
        3: true,
        4: true,
      });
      if (clearAll) {
        expect(engine.getCellData(sheetId, 1, 0)?.format).toBeUndefined();
        expect(getCellBorderStyle(
          engine.getSheet(sheetId)?.borderEdges,
          2,
          0,
          "left",
        )).toBeUndefined();
      } else {
        expect(engine.getCellData(sheetId, 1, 0)?.format)
          .toMatchObject({ bgColor: "#dcfce7", bold: true });
        expect(getCellBorderStyle(
          engine.getSheet(sheetId)?.borderEdges,
          2,
          0,
          "left",
        )).toMatchObject({ color: "#16a34a", width: 2 });
      }

      const after = captureDocument(engine, session, [sheetId]);
      expect(after.history.undo).toEqual([clearAll ? "snapshot" : "cellRange"]);
      session.undo();
      expect(withoutHistory(captureDocument(engine, session, [sheetId])))
        .toEqual(withoutHistory(before));
      session.redo();
      expect(withoutHistory(captureDocument(engine, session, [sheetId])))
        .toEqual(withoutHistory(after));
    });
  }
});

describe("seeded SpreadsheetSession fill and cell-shift transactions", () => {
  for (const seed of RANGE_MUTATION_CASE_SEEDS.slice(0, 4)) {
    it(`${seedLabel(seed)} fill`, () => {
      const generated = new ReplayableRangeMutationCase(seed);
      const { engine, session, sheetId } = createHarness();
      const multiplier = generated.integer(2, 5);
      engine.setCellInput(sheetId, 0, 1, String(multiplier));
      engine.setCellInput(sheetId, 1, 1, String(multiplier + 1));
      engine.setCellInput(sheetId, 2, 1, String(multiplier + 2));
      engine.setCellInput(sheetId, 3, 1, String(multiplier + 3));
      engine.writeCells([{
        kind: "input",
        sheetId,
        row: 0,
        col: 0,
        input: "=B1*2",
        hyperlink: { kind: "external", target: "https://fill.example.test" },
      }]);
      engine.formatCells(sheetId, [{ row: 0, col: 0 }], { bgColor: "#fde68a", bold: true });
      engine.patchBorderEdges(sheetId, [{
        key: createBorderEdgeKey("vertical", 0, 0),
        owner: "end",
        style: { color: "#d97706", lineStyle: "dotted", width: 2 },
      }]);
      engine.addListDataValidationRule(sheetId, {
        ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
        source: {
          kind: "literal",
          values: Array.from({ length: 4 }, (_, index) => String((multiplier + index) * 2)),
        },
        invalidBehavior: "warn",
      });
      attachCellAnnotations(engine, sheetId, { row: 0, col: 0 }, {
        note: { author: "Fill", text: `seed:${seed}` },
        commentThread: RANGE_MUTATION_THREAD,
      });
      expect(engine.hideRows(sheetId, 2)).toBe(true);
      expect(engine.setFilteredRows(sheetId, [3])).toBe(true);
      session.selection.setRange({ row: 0, col: 0 }, { row: 3, col: 0 });

      const before = captureDocument(engine, session, [sheetId]);
      expect(session.fill.execute({ kind: "fillSelection", direction: "down" })).toBe(true);
      expect(Array.from({ length: 4 }, (_, row) => (
        engine.getCellData(sheetId, row, 0)?.input
      ))).toEqual(["=B1*2", "=B2*2", "=B3*2", "=B4*2"]);
      for (let row = 0; row < 4; row += 1) {
        expect(engine.getCellData(sheetId, row, 0)).toMatchObject({
          format: { bgColor: "#fde68a", bold: true },
          hyperlink: { target: "https://fill.example.test" },
          note: { author: "Fill", text: `seed:${seed}` },
          commentThread: RANGE_MUTATION_THREAD,
        });
        expect(engine.getDataValidationRule(sheetId, { row, col: 0 })?.condition)
          .toMatchObject({ kind: "list" });
      }
      expect(engine.getSheet(sheetId)?.hiddenRows).toEqual({ 2: true });
      expect(engine.getSheet(sheetId)?.filteredRows).toEqual({ 3: true });

      const after = captureDocument(engine, session, [sheetId]);
      expect(after.history).toEqual({ redo: [], undo: ["snapshot"] });
      session.undo();
      expect(withoutHistory(captureDocument(engine, session, [sheetId])))
        .toEqual(withoutHistory(before));
      session.redo();
      expect(withoutHistory(captureDocument(engine, session, [sheetId])))
        .toEqual(withoutHistory(after));
    });

    it(`${seedLabel(seed)} insert-delete-cells`, () => {
      const generated = new ReplayableRangeMutationCase(seed);
      const vertical = generated.boolean();
      const { engine, session, sheetId } = createHarness();
      const selected = { row: 1, col: 1 };
      const next = vertical ? { row: 2, col: 1 } : { row: 1, col: 2 };
      engine.writeCells([{
        kind: "input",
        sheetId,
        ...selected,
        input: `seed-${seed}`,
        hyperlink: { kind: "external", target: "https://shift.example.test" },
      }]);
      engine.setCellInput(sheetId, next.row, next.col, "tail");
      attachCellAnnotations(engine, sheetId, selected, {
        note: { author: "Shift", text: `seed:${seed}` },
        commentThread: RANGE_MUTATION_THREAD,
      });
      engine.setCellInput(
        sheetId,
        0,
        5,
        vertical ? "=B2" : "=B2",
      );
      session.selection.setActiveCell(selected);
      const baseline = captureDocument(engine, session, [sheetId]);

      expect(session.structural.insertCells(vertical ? "down" : "right")).toBe(true);
      const shifted = vertical ? { row: 2, col: 1 } : { row: 1, col: 2 };
      expect(engine.getCellData(sheetId, shifted.row, shifted.col)).toMatchObject({
        input: `seed-${seed}`,
        hyperlink: { target: "https://shift.example.test" },
        note: { author: "Shift", text: `seed:${seed}` },
        commentThread: RANGE_MUTATION_THREAD,
      });
      expect(engine.getCellData(sheetId, 0, 5)?.input).toBe(
        vertical ? "=B3" : "=C2",
      );
      const inserted = captureDocument(engine, session, [sheetId]);
      expect(inserted.history.undo).toEqual(["snapshot"]);
      session.undo();
      expect(withoutHistory(captureDocument(engine, session, [sheetId])))
        .toEqual(withoutHistory(baseline));
      session.redo();
      expect(withoutHistory(captureDocument(engine, session, [sheetId])))
        .toEqual(withoutHistory(inserted));

      expect(session.structural.deleteCells(vertical ? "up" : "left")).toBe(true);
      expect(withoutHistory(captureDocument(engine, session, [sheetId])))
        .toEqual(withoutHistory(baseline));
      expect(captureHistoryShape(session).undo).toEqual(["snapshot", "snapshot"]);
      session.undo();
      expect(withoutHistory(captureDocument(engine, session, [sheetId])))
        .toEqual(withoutHistory(inserted));
      session.redo();
      expect(withoutHistory(captureDocument(engine, session, [sheetId])))
        .toEqual(withoutHistory(baseline));
    });

    it(`${seedLabel(seed)} clipboard-insert-cells`, () => {
      const generated = new ReplayableRangeMutationCase(seed);
      const vertical = generated.boolean();
      const cut = generated.boolean();
      const { engine, session, sheetId } = createHarness();
      const source = { row: 8, col: 8 };
      const target = { row: 1, col: 1 };
      const shiftedTarget = vertical ? { row: 2, col: 1 } : { row: 1, col: 2 };
      engine.writeCells([{
        kind: "input",
        sheetId,
        ...source,
        input: `insert-${seed}`,
        hyperlink: { kind: "external", target: "https://insert.example.test" },
      }, {
        kind: "input",
        sheetId,
        ...target,
        input: "shift me",
        hyperlink: { kind: "external", target: "https://shifted.example.test" },
      }]);
      attachCellAnnotations(engine, sheetId, source, {
        note: { author: "Insert", text: `seed:${seed}` },
        commentThread: RANGE_MUTATION_THREAD,
      });
      attachCellAnnotations(engine, sheetId, target, {
        note: { author: "Shifted", text: "moves with target" },
        commentThread: RANGE_MUTATION_THREAD,
      });
      session.selection.setActiveCell(source);
      if (cut) session.clipboard.cut();
      else session.clipboard.copy();
      session.selection.setActiveCell(target);
      const before = captureDocument(engine, session, [sheetId]);

      expect(session.clipboard.insertCells(vertical ? "down" : "right")).toBe(true);
      const placedCell = engine.getCellData(sheetId, target.row, target.col);
      expect(placedCell).toMatchObject({
        input: `insert-${seed}`,
        hyperlink: { target: "https://insert.example.test" },
        note: { author: "Insert", text: `seed:${seed}` },
      });
      if (cut) expect(placedCell?.commentThread).toEqual(RANGE_MUTATION_THREAD);
      else expectCopiedCommentThread(placedCell?.commentThread, RANGE_MUTATION_THREAD);
      expect(engine.getCellData(
        sheetId,
        shiftedTarget.row,
        shiftedTarget.col,
      )).toMatchObject({
        input: "shift me",
        hyperlink: { target: "https://shifted.example.test" },
        note: { author: "Shifted", text: "moves with target" },
        commentThread: RANGE_MUTATION_THREAD,
      });
      if (cut) {
        expect(engine.getCellData(sheetId, source.row, source.col)).toBeUndefined();
      } else {
        expect(engine.getCellData(sheetId, source.row, source.col)).toMatchObject({
          note: { author: "Insert", text: `seed:${seed}` },
          commentThread: RANGE_MUTATION_THREAD,
        });
      }

      const after = captureDocument(engine, session, [sheetId]);
      expect(after.history).toEqual({ redo: [], undo: ["snapshot"] });
      session.undo();
      expect(withoutHistory(captureDocument(engine, session, [sheetId])))
        .toEqual(withoutHistory(before));
      session.redo();
      expect(withoutHistory(captureDocument(engine, session, [sheetId])))
        .toEqual(withoutHistory(after));
    });
  }
});

describe("SpreadsheetSession supported range-mutation rejection boundaries", () => {
  it("keeps merged paste as an atomic no-op and rejects fill/sort without history", () => {
    const { engine, session, sheetId } = createHarness();
    engine.setCellInput(sheetId, 0, 0, "source");
    session.selection.setActiveCell({ row: 0, col: 0 });
    session.clipboard.copy();
    expect(engine.mergeRange(sheetId, {
      topLeft: { row: 3, col: 3 },
      bottomRight: { row: 4, col: 3 },
    })).toMatchObject({ ok: true, changed: true });
    session.selection.setActiveCell({ row: 3, col: 3 });
    const before = captureDocument(engine, session, [sheetId]);

    expect(session.clipboard.paste()).toEqual({ ok: true });
    expect(engine.getCellData(sheetId, 3, 3)).toBeUndefined();
    expect(captureHistoryShape(session)).toEqual({ redo: [], undo: [] });
    expect(session.getState().clipboardMode).toBe("copy");
    expect(session.clipboard.getPayload()).not.toBeNull();
    session.selection.setRange({ row: 3, col: 3 }, { row: 4, col: 3 });
    expect(session.fill.execute({ kind: "fillSelection", direction: "down" })).toBe(false);
    const mergedBounds = normalizeBounds({
      start: { row: 2, col: 3 },
      end: { row: 5, col: 3 },
    });
    expect(session.filters.sortRangeByColumn(mergedBounds, 3, "asc")).toBe(false);
    expect(session.filters.sortRangeByColor(
      mergedBounds,
      3,
      "bgColor",
      "#ffffff",
    )).toBe(false);
    expect(captureDocument(engine, session, [sheetId])).toEqual(before);
  });

  it("rejects PivotTable result paste and fill atomically", () => {
    const { engine, session, sheetId } = createHarness();
    [
      ["Region", "Sales"],
      ["North", "10"],
      ["South", "20"],
    ].forEach((row, rowIndex) => {
      row.forEach((value, colIndex) => {
        engine.setCellInput(sheetId, rowIndex, colIndex, value);
      });
    });
    const sourceId = "range-mutation-pivot-source";
    engine.addPivotSource(createPivotRangeSource({
      id: sourceId,
      sheetId,
      range: { start: { row: 0, col: 0 }, end: { row: 2, col: 1 } },
    }));
    const definition: PivotDefinition = {
      rowFieldIds: [`${sourceId}:field:1`],
      columnFieldIds: [],
      filters: [],
      measures: [{
        id: "range-mutation-sales-sum",
        sourceFieldId: `${sourceId}:field:2`,
        caption: "Sum of Sales",
        summarizeBy: "sum",
      }],
    };
    const created = engine.createPivotTable({
      sourceId,
      sheetId,
      anchor: { row: 7, col: 0 },
      definition,
    });
    if (!created.ok) throw new Error("Expected PivotTable fixture");
    engine.setCellInput(sheetId, 0, 5, "paste source");
    session.selection.setActiveCell({ row: 0, col: 5 });
    session.clipboard.copy();
    session.selection.setActiveCell({ row: 8, col: 0 });
    const before = captureDocument(engine, session, [sheetId]);

    expect(session.toolbar.clearSelectedAll()).toMatchObject({
      ok: false,
      error: { code: "protectedPivotTableRegion" },
    });
    expect(captureDocument(engine, session, [sheetId])).toEqual(before);

    expect(session.clipboard.paste()).toMatchObject({
      ok: false,
      error: { code: "protectedPivotTableRegion" },
    });
    session.selection.setRange({ row: 7, col: 0 }, { row: 8, col: 0 });
    expect(session.fill.execute({ kind: "fillSelection", direction: "down" })).toBe(false);
    const pivotBounds = normalizeBounds({
      start: { row: 7, col: 0 },
      end: { row: 9, col: 1 },
    });
    expect(session.filters.sortRangeByColumn(pivotBounds, 0, "asc")).toBe(false);
    expect(session.filters.sortRangeByColor(
      pivotBounds,
      0,
      "textColor",
      "#000000",
    )).toBe(false);
    expect(captureDocument(engine, session, [sheetId])).toEqual(before);
  });

  it("rejects sorting a spill footprint without history or spill damage", () => {
    const { engine, session, sheetId } = createHarness();
    engine.setCellInput(sheetId, 0, 0, "Value");
    engine.setCellInput(sheetId, 1, 0, "=SEQUENCE(2,1,10,5)");
    expect(engine.getCellData(sheetId, 2, 0)?.spill).toMatchObject({
      kind: "child",
      anchor: { row: 1, col: 0 },
    });
    const bounds = normalizeBounds({
      start: { row: 0, col: 0 },
      end: { row: 3, col: 0 },
    });
    const before = captureDocument(engine, session, [sheetId]);

    expect(session.filters.sortRangeByColumn(bounds, 0, "asc")).toBe(false);
    expect(session.filters.sortRangeByColor(
      bounds,
      0,
      "bgColor",
      "#ffffff",
    )).toBe(false);
    expect(captureDocument(engine, session, [sheetId])).toEqual(before);
  });

  it("does not record invalid filter-target column or color sorts", () => {
    const { engine, session, sheetId } = createHarness();
    engine.setCellInput(sheetId, 0, 0, "Value");
    engine.setCellInput(sheetId, 1, 0, "2");
    engine.setCellInput(sheetId, 2, 0, "1");
    const bounds = normalizeBounds({
      start: { row: 0, col: 0 },
      end: { row: 2, col: 0 },
    });
    expect(engine.applyRangeFilter(sheetId, bounds, {})).toBe(true);
    const target = { kind: "range", sheetId } as const;
    const before = captureDocument(engine, session, [sheetId]);

    expect(session.filters.sortFilterTargetByColumn(target, 4, "asc")).toBe(false);
    expect(session.filters.sortFilterTargetByColor(
      target,
      4,
      "bgColor",
      "#ffffff",
    )).toBe(false);
    expect(captureDocument(engine, session, [sheetId])).toEqual(before);
  });
});
