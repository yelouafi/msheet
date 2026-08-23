import { FORMULA_FUNCTION_PACKS } from "@msheet/formula-packs-full-preset";
import { getEffectiveCellFormat } from "@msheet/conditional-formatting";
import type { CellCommentThread } from "@msheet/core/types";
import {
  SpreadsheetEngine,
  type PersistenceAdapter,
} from "@msheet/workbook";
import { describe, expect, it, vi } from "vitest";
import { SpreadsheetSession } from "../SpreadsheetSession";
import {
  cloneClipboard,
  isSpreadsheetClipboardPayload,
} from "../clipboard";
import {
  createInsertCopyHarness,
  expectCopiedSourceAtTarget,
  expectCopySourcePreserved,
  expectShiftedCopyLane,
  INSERT_COPY_CASES,
  INSERT_COPY_SOURCE_RANGE,
  INSERT_COPY_TARGET_RANGE,
  prepareInsertCopy,
  type InsertCopyShift,
} from "./helpers/insert-copy-cells-invariants";

const FOREIGN_PARTICIPANT_ID = "71111111-1111-4111-8111-111111111111";
const FOREIGN_ROOT_COMMENT_ID = "72222222-2222-4222-8222-222222222222";
const FOREIGN_REPLY_COMMENT_ID = "73333333-3333-4333-8333-333333333333";
const FOREIGN_MENTION_ID = "74444444-4444-4444-8444-444444444444";

function foreignParticipantThread(): CellCommentThread {
  return {
    persons: [{
      id: FOREIGN_PARTICIPANT_ID,
      displayName: "Foreign Ada",
      userId: "foreign-ada@example.test",
    }],
    comments: [{
      id: FOREIGN_ROOT_COMMENT_ID,
      personId: FOREIGN_PARTICIPANT_ID,
      createdAt: "2026-08-22T10:00:00.000Z",
      text: "Ask Ada",
      mentions: [{
        id: FOREIGN_MENTION_ID,
        personId: FOREIGN_PARTICIPANT_ID,
        startIndex: 4,
        length: 3,
      }],
    }, {
      id: FOREIGN_REPLY_COMMENT_ID,
      parentId: FOREIGN_ROOT_COMMENT_ID,
      personId: FOREIGN_PARTICIPANT_ID,
      createdAt: "2026-08-22T10:05:00.000Z",
      text: "Reviewed",
    }],
  };
}

function residentParticipantThread(identical: boolean): CellCommentThread {
  return {
    persons: [{
      id: FOREIGN_PARTICIPANT_ID,
      displayName: identical ? "Foreign Ada" : "Resident Ada",
      userId: identical
        ? "foreign-ada@example.test"
        : "resident-ada@example.test",
    }],
    comments: [{
      id: "75555555-5555-4555-8555-555555555555",
      personId: FOREIGN_PARTICIPANT_ID,
      createdAt: "2026-08-22T09:00:00.000Z",
      text: "Resident thread",
    }],
  };
}

describe("contiguous Insert Copied Cells bundle invariants", () => {
  it.each(INSERT_COPY_CASES)(
    "$scope / shift $shift preserves the source, transfers every rich store, and shifts the target lane",
    (testCase) => {
      const harness = createInsertCopyHarness(testCase);
      prepareInsertCopy(harness);
      const clipboardBefore = harness.session.clipboard.getPayload();

      expect(harness.session.clipboard.insertCells(testCase.shift)).toBe(true);

      expectCopiedSourceAtTarget(harness);
      expectCopySourcePreserved(harness);
      expectShiftedCopyLane(harness);
      expect(harness.session.clipboard.getPayload()).toEqual(clipboardBefore);
      expect(harness.session.clipboard.getOverlayModel()).toEqual({
        hasClipboard: true,
        mode: "copy",
        visible: false,
      });
    },
  );

  it.each(INSERT_COPY_CASES)(
    "$scope / shift $shift publishes once and records exact reusable undo/redo history",
    (testCase) => {
      const harness = createInsertCopyHarness(testCase);
      prepareInsertCopy(harness);
      const documentBefore = harness.engine.createDocumentSnapshot();
      const revisionBefore = harness.engine.getRuntimeRevision();
      const clipboardBefore = harness.session.clipboard.getPayload();
      const listener = vi.fn();
      const unsubscribe = harness.engine.subscribe(listener);

      expect(documentBefore).toEqual(harness.baselineDocument);
      expect(harness.session.getState()).toMatchObject({
        historyHeadVersion: 0,
        undoStack: [],
        redoStack: [],
      });
      expect(harness.session.clipboard.insertCells(testCase.shift)).toBe(true);

      const documentAfter = harness.engine.createDocumentSnapshot();
      const revisionAfter = harness.engine.getRuntimeRevision();
      const historyEntry = harness.session.getState().undoStack[0];
      expect.soft(revisionAfter).toBe(revisionBefore + 1);
      expect.soft(listener).toHaveBeenCalledTimes(1);
      expect.soft(historyEntry).toMatchObject({
        kind: "snapshot",
        before: expect.any(Object),
        after: expect.any(Object),
      });
      expect.soft(harness.session.getState()).toMatchObject({
        historyHeadVersion: 1,
        undoStack: [historyEntry],
        redoStack: [],
        clipboardMode: "copy",
        clipboardOverlayVisible: false,
        selection: {
          activeCell: INSERT_COPY_TARGET_RANGE.start,
          ranges: [INSERT_COPY_TARGET_RANGE],
        },
      });
      expect.soft(harness.session.clipboard.getPayload()).toEqual(clipboardBefore);

      listener.mockClear();
      harness.session.undo();
      expect.soft(harness.engine.createDocumentSnapshot()).toEqual(documentBefore);
      expect.soft(harness.engine.getRuntimeRevision()).toBe(revisionAfter + 1);
      expect.soft(listener).toHaveBeenCalledTimes(1);
      expect.soft(harness.session.getState()).toMatchObject({
        historyHeadVersion: 2,
        undoStack: [],
        redoStack: [historyEntry],
        clipboardMode: "copy",
        clipboardOverlayVisible: false,
      });
      expect.soft(harness.session.clipboard.getPayload()).toEqual(clipboardBefore);

      listener.mockClear();
      harness.session.redo();
      expect.soft(harness.engine.createDocumentSnapshot()).toEqual(documentAfter);
      expect.soft(harness.engine.getRuntimeRevision()).toBe(revisionAfter + 2);
      expect.soft(listener).toHaveBeenCalledTimes(1);
      expect.soft(harness.session.getState()).toMatchObject({
        historyHeadVersion: 3,
        undoStack: [historyEntry],
        redoStack: [],
        clipboardMode: "copy",
        clipboardOverlayVisible: false,
      });
      expect.soft(harness.session.clipboard.getPayload()).toEqual(clipboardBefore);
      unsubscribe();
    },
  );

  it("keeps a successful copied payload reusable for a second Insert Copied Cells command", () => {
    const harness = createInsertCopyHarness({ scope: "cross-sheet", shift: "down" });
    prepareInsertCopy(harness);
    const clipboardBefore = harness.session.clipboard.getPayload();

    expect(harness.session.clipboard.insertCells("down")).toBe(true);
    harness.session.selection.setActiveCell({ row: 9, col: 8 });
    expect(harness.session.clipboard.insertCells("down")).toBe(true);

    expect(harness.engine.getCellData(harness.targetSheetId, 9, 8)).toMatchObject({
      input: "Source",
      note: { author: "Ada", text: "Source copy note" },
    });
    expect(harness.engine.getCellData(harness.targetSheetId, 9, 9)?.input)
      .toBe("=I10&\"-copy\"");
    expect(harness.session.clipboard.getPayload()).toEqual(clipboardBefore);
    expect(harness.session.clipboard.getOverlayModel()).toEqual({
      hasClipboard: true,
      mode: "copy",
      visible: false,
    });
    expect(harness.session.getState().undoStack).toHaveLength(2);
  });

  it("places a detached copied formula after its captured source sheet is removed", () => {
    const engine = new SpreadsheetEngine({ cols: 10, persistence: null, rows: 10 });
    const sourceSheetId = engine.getState().sheetOrder[0]!;
    expect(engine.renameSheet(sourceSheetId, "Detached Origin")).toBe(true);
    const targetSheetId = engine.addSheet();
    expect(engine.renameSheet(targetSheetId, "Detached Target")).toBe(true);
    expect(engine.setCellInput(sourceSheetId, 0, 0, "='Detached Origin'!B1"))
      .toEqual({ ok: true });
    const session = new SpreadsheetSession(engine);
    session.sheets.setActiveSheet(sourceSheetId);
    session.selection.setActiveCell({ row: 0, col: 0 });
    session.clipboard.copy();
    const clipboardBefore = session.clipboard.getPayload();
    expect(clipboardBefore?.clipboard).toMatchObject({
      sourceSheetId,
      sourceSheetName: "Detached Origin",
    });
    expect(clipboardBefore?.clipboard.copySource?.runtimeIdentity)
      .toBe(engine.getRuntimeIdentity());
    session.sheets.setActiveSheet(targetSheetId);
    expect(session.sheets.removeSheet(sourceSheetId)).toBe(true);
    expect(engine.getSheet(sourceSheetId)).toBeUndefined();
    session.selection.setActiveCell({ row: 1, col: 1 });

    expect(session.clipboard.insertCells("down")).toBe(true);

    expect(engine.getCellData(targetSheetId, 1, 1)?.input)
      .toBe("='Detached Origin'!C2");
    expect(session.clipboard.getPayload()).toEqual(clipboardBefore);
    expect(session.clipboard.getOverlayModel()).toEqual({
      hasClipboard: true,
      mode: "copy",
      visible: false,
    });
  });

  it("renames explicit self qualifiers before structurally translating copied formula owners", () => {
    const engine = new SpreadsheetEngine({ cols: 12, persistence: null, rows: 12 });
    const sheetId = engine.getState().sheetOrder[0]!;
    expect(engine.renameSheet(sheetId, "Copy Origin")).toBe(true);
    const source = { row: 0, col: 0 };
    const sourcePeer = { row: 0, col: 1 };
    const target = { row: 4, col: 4 };
    const targetPeer = { row: 4, col: 5 };
    const qualifiedTarget = "='Copy Origin'!E5";
    expect(engine.writeCells([{
      kind: "input",
      sheetId,
      ...source,
      input: qualifiedTarget,
    }, {
      kind: "input",
      sheetId,
      ...sourcePeer,
      input: "20",
    }, {
      kind: "input",
      sheetId,
      ...target,
      input: "10",
    }, {
      kind: "input",
      sheetId,
      ...targetPeer,
      input: "lane peer",
    }])).toEqual({ ok: true });
    expect(engine.addConditionalFormatRule(sheetId, {
      ranges: [{ start: source, end: sourcePeer }],
      condition: { type: "formula", formula: `${qualifiedTarget}>0` },
      format: { bold: true },
    })).not.toBeNull();
    expect(engine.addCustomFormulaDataValidationRule(sheetId, {
      ranges: [{ start: source, end: source }],
      formula: `${qualifiedTarget}>0`,
      formulaAnchor: source,
      invalidBehavior: "allow",
    })).not.toBeNull();
    expect(engine.addNumericDataValidationRule(sheetId, {
      ranges: [{ start: sourcePeer, end: sourcePeer }],
      mode: "wholeNumber",
      operator: "greaterThan",
      operand: { kind: "formula", formula: qualifiedTarget },
      invalidBehavior: "allow",
    })).not.toBeNull();
    const session = new SpreadsheetSession(engine);
    session.selection.setRange(source, sourcePeer);
    session.clipboard.copy();
    const clipboardBefore = session.clipboard.getPayload();
    expect(clipboardBefore?.clipboard).toMatchObject({
      sourceSheetName: "Copy Origin",
      copySource: { runtimeIdentity: engine.getRuntimeIdentity() },
    });
    expect(engine.renameSheet(sheetId, "Renamed Origin")).toBe(true);
    session.selection.setActiveCell(target);

    expect(session.clipboard.insertCells("down")).toBe(true);

    expect(engine.getCellData(sheetId, source.row, source.col)?.input)
      .toBe("='Renamed Origin'!E6");
    expect(engine.getCellData(sheetId, target.row, target.col)?.input)
      .toBe("='Renamed Origin'!I10");
    expect(engine.getCellData(sheetId, target.row + 1, target.col)?.input).toBe("10");
    expect(engine.getCellData(sheetId, target.row + 1, targetPeer.col)?.input)
      .toBe("lane peer");
    expect(engine.getDataValidationRule(sheetId, target)?.condition).toMatchObject({
      kind: "customFormula",
      formula: "='Renamed Origin'!I10>0",
      formulaAnchor: target,
    });
    expect(engine.getDataValidationRule(sheetId, targetPeer)?.condition).toMatchObject({
      kind: "number",
      operand: {
        kind: "formula",
        formula: "='Renamed Origin'!I10",
      },
      formulaAnchor: targetPeer,
    });
    expect(engine.getSheet(sheetId)?.conditionalFormats?.find((rule) => (
      rule.ranges.some((range) => range.start.row <= target.row
        && range.end.row >= target.row
        && range.start.col <= target.col
        && range.end.col >= target.col)
    ))?.condition).toEqual({
      type: "formula",
      formula: "='Renamed Origin'!I10>0",
    });
    expect(session.clipboard.getPayload()).toEqual(clipboardBefore);
  });

  it.each([true, false])(
    "keeps a foreign colliding source detached when identity provenance is %s",
    (includeIdentity) => {
      const foreignEngine = new SpreadsheetEngine({
        cols: 12,
        persistence: null,
        rows: 12,
      });
      const foreignSheetId = foreignEngine.getState().sheetOrder[0]!;
      expect(foreignEngine.renameSheet(foreignSheetId, "Shared Origin")).toBe(true);
      expect(foreignEngine.setCellInput(
        foreignSheetId,
        0,
        0,
        "='Shared Origin'!E5",
      ))
        .toEqual({ ok: true });
      const foreignSession = new SpreadsheetSession(foreignEngine);
      foreignSession.selection.setActiveCell({ row: 0, col: 0 });
      foreignSession.clipboard.copy();
      const foreignPayload = foreignSession.clipboard.getPayload();
      if (!foreignPayload) throw new Error("Expected a foreign copy payload.");
      const clipboard = cloneClipboard(foreignPayload.clipboard);
      if (!includeIdentity) delete clipboard.copySource;

      const engine = new SpreadsheetEngine({ cols: 12, persistence: null, rows: 12 });
      const collidingSheetId = engine.getState().sheetOrder[0]!;
      expect(collidingSheetId).toBe(foreignSheetId);
      expect(engine.renameSheet(collidingSheetId, "Shared Origin")).toBe(true);
      expect(engine.renameSheet(collidingSheetId, "Local Alias")).toBe(true);
      expect(engine.setCellInput(collidingSheetId, 4, 4, "LANE"))
        .toEqual({ ok: true });
      const session = new SpreadsheetSession(engine);
      session.getState().clipboard = clipboard;
      session.getState().clipboardMode = "copy";
      session.getState().clipboardOverlayVisible = true;
      session.selection.setActiveCell({ row: 4, col: 4 });

      expect(isSpreadsheetClipboardPayload({
        clipboard,
        clipboardMode: "copy",
      })).toBe(true);
      expect(clipboard.copySource?.runtimeIdentity).not.toBe(engine.getRuntimeIdentity());
      expect(session.clipboard.insertCells("down")).toBe(true);

      // The foreign host stays `Shared Origin`; the colliding local sheet id
      // must not alias it to `Local Alias` and structurally retarget E5 to E6.
      expect(engine.getCellData(collidingSheetId, 4, 4)?.input)
        .toBe("='Shared Origin'!I9");
      expect(engine.getCellData(collidingSheetId, 5, 4)?.input).toBe("LANE");
      expect(foreignEngine.getCellData(foreignSheetId, 0, 0)?.input)
        .toBe("='Shared Origin'!E5");
    },
  );

  it.each([{
    identical: false,
    label: "rebases a conflicting",
  }, {
    identical: true,
    label: "reuses an identical",
  }])(
    "$label foreign participant UUID without mutating either source",
    ({ identical }) => {
      const foreignThread = foreignParticipantThread();
      const foreignEngine = new SpreadsheetEngine({
        cols: 12,
        persistence: null,
        rows: 12,
      });
      const foreignSheetId = foreignEngine.getState().sheetOrder[0]!;
      expect(foreignEngine.writeCells([{
        kind: "input",
        sheetId: foreignSheetId,
        row: 0,
        col: 0,
        input: "Foreign threaded cell",
        commentThread: foreignThread,
      }])).toEqual({ ok: true });
      const foreignSession = new SpreadsheetSession(foreignEngine);
      foreignSession.selection.setActiveCell({ row: 0, col: 0 });
      foreignSession.clipboard.copy();
      const foreignPayload = foreignSession.clipboard.getPayload();
      if (!foreignPayload) throw new Error("Expected a foreign copy payload.");

      const engine = new SpreadsheetEngine({ cols: 12, persistence: null, rows: 12 });
      const targetSheetId = engine.getState().sheetOrder[0]!;
      const residentThread = residentParticipantThread(identical);
      expect(engine.writeCells([{
        kind: "input",
        sheetId: targetSheetId,
        row: 0,
        col: 0,
        input: "Resident threaded cell",
        commentThread: residentThread,
      }])).toEqual({ ok: true });
      const session = new SpreadsheetSession(engine);
      session.getState().clipboard = cloneClipboard(foreignPayload.clipboard);
      session.getState().clipboardMode = "copy";
      session.getState().clipboardOverlayVisible = true;
      session.selection.setActiveCell({ row: 4, col: 4 });

      expect(session.clipboard.insertCells("down")).toBe(true);

      expect(engine.getCellData(targetSheetId, 0, 0)?.commentThread)
        .toEqual(residentThread);
      expect(foreignEngine.getCellData(foreignSheetId, 0, 0)?.commentThread)
        .toEqual(foreignThread);
      const placed = engine.getCellData(targetSheetId, 4, 4)?.commentThread;
      const placedPersonId = placed?.persons[0]?.id;
      expect(placedPersonId).toBeDefined();
      if (identical) {
        expect(placedPersonId).toBe(FOREIGN_PARTICIPANT_ID);
        expect(placed?.persons).toEqual(foreignThread.persons);
      } else {
        expect(placedPersonId).not.toBe(FOREIGN_PARTICIPANT_ID);
        expect(placed?.persons[0]).toEqual({
          ...foreignThread.persons[0],
          id: placedPersonId,
        });
      }
      expect(placed?.comments.map((comment) => comment.personId))
        .toEqual([placedPersonId, placedPersonId]);
      expect(placed?.comments[0]?.mentions?.[0]?.personId).toBe(placedPersonId);
      expect(placed?.comments[1]?.parentId).toBe(placed?.comments[0]?.id);
      expect(session.clipboard.getPayload()?.clipboard.cells["0,0"]?.commentThread)
        .toEqual(foreignThread);
    },
  );

  it("preserves overlapping conditional-format order and stop-if-true semantics", () => {
    const engine = new SpreadsheetEngine({ cols: 12, persistence: null, rows: 12 });
    const sourceSheetId = engine.getState().sheetOrder[0]!;
    const targetSheetId = engine.addSheet();
    const source = { row: 0, col: 0 };
    const target = { row: 4, col: 4 };
    expect(engine.setCellInput(sourceSheetId, source.row, source.col, "Match"))
      .toEqual({ ok: true });
    const lowerRuleId = engine.addConditionalFormatRule(sourceSheetId, {
      ranges: [{ start: source, end: source }],
      condition: { type: "text", operator: "contains", value: "Match" },
      format: { bgColor: "#2563eb", italic: true },
    });
    const topRuleId = engine.addConditionalFormatRule(sourceSheetId, {
      ranges: [{ start: source, end: source }],
      condition: { type: "text", operator: "contains", value: "Match" },
      format: { bgColor: "#dc2626", bold: true },
      stopIfTrue: true,
    });
    expect(lowerRuleId).not.toBeNull();
    expect(topRuleId).not.toBeNull();
    expect(engine.getSheet(sourceSheetId)?.conditionalFormats?.map((rule) => rule.id))
      .toEqual([topRuleId, lowerRuleId]);
    const session = new SpreadsheetSession(engine);
    prepareSmallCopy(session, sourceSheetId, targetSheetId, source, target);

    expect(session.clipboard.insertCells("down")).toBe(true);

    const targetRules = engine.getSheet(targetSheetId)?.conditionalFormats ?? [];
    expect(targetRules).toHaveLength(2);
    expect(targetRules.map((rule) => ({
      bgColor: rule.format.bgColor,
      priority: rule.priority,
      stopIfTrue: rule.stopIfTrue,
    }))).toEqual([{
      bgColor: "#dc2626",
      priority: 0,
      stopIfTrue: true,
    }, {
      bgColor: "#2563eb",
      priority: 1,
      stopIfTrue: undefined,
    }]);
    expect(targetRules.map((rule) => rule.id)).not.toContain(topRuleId);
    expect(targetRules.map((rule) => rule.id)).not.toContain(lowerRuleId);

    const document = engine.createDocumentSnapshot();
    const targetSheet = document.sheets[targetSheetId]!;
    const settings = engine.getSettings();
    const effective = getEffectiveCellFormat(
      targetSheet,
      target,
      engine.getCellData(targetSheetId, target.row, target.col)?.format,
      {
        sheets: document.sheets,
        sheetOrder: document.sheetOrder,
        namedRanges: document.namedRanges,
        locale: engine.getLocale(),
        dateOrderPreference: engine.getDateOrderPreference(),
        decimalSeparator: settings.decimalSeparator,
        thousandsSeparator: settings.thousandsSeparator,
        functionRegistry: engine.getFormulaFunctionRegistry(),
      },
    );
    expect(effective).toMatchObject({ bgColor: "#dc2626", bold: true });
    expect(effective?.italic).toBeUndefined();
  });

  it("surfaces a genuine copied-validation warning while keeping the copy reusable", () => {
    const engine = new SpreadsheetEngine({ cols: 10, persistence: null, rows: 10 });
    const sourceSheetId = engine.getState().sheetOrder[0]!;
    const targetSheetId = engine.addSheet();
    const source = { row: 0, col: 0 };
    const target = { row: 3, col: 3 };
    expect(engine.setCellInput(sourceSheetId, source.row, source.col, "Warned"))
      .toEqual({ ok: true });
    expect(engine.addListDataValidationRule(sourceSheetId, {
      ranges: [{ start: source, end: source }],
      values: ["Allowed"],
      allowBlank: false,
      invalidBehavior: "warn",
    })).not.toBeNull();
    const session = new SpreadsheetSession(engine);
    prepareSmallCopy(session, sourceSheetId, targetSheetId, source, target);
    const clipboardBefore = session.clipboard.getPayload();

    expect(session.clipboard.insertCells("down")).toBe(true);

    expect(session.dataValidation.getFeedbackReadModel()).toMatchObject({
      kind: "warning",
      sheetId: targetSheetId,
      coord: target,
    });
    expect(session.clipboard.getPayload()).toEqual(clipboardBefore);
    expect(session.clipboard.getOverlayModel()).toEqual({
      hasClipboard: true,
      mode: "copy",
      visible: false,
    });
  });

  it.each(["down", "right"] as const)(
    "clears destination CF/DV for a metadata-empty copied %s bundle while shifting the old rules",
    (shift) => {
      const engine = new SpreadsheetEngine({ cols: 10, persistence: null, rows: 10 });
      const sourceSheetId = engine.getState().sheetOrder[0]!;
      const targetSheetId = engine.addSheet();
      const source = { row: 0, col: 0 };
      const target = { row: 3, col: 3 };
      const shifted = shift === "down"
        ? { row: 4, col: 3 }
        : { row: 3, col: 4 };
      expect(engine.setCellInput(sourceSheetId, source.row, source.col, "plain copy"))
        .toEqual({ ok: true });
      expect(engine.setCellInput(targetSheetId, target.row, target.col, "rich target"))
        .toEqual({ ok: true });
      const conditionalFormatId = engine.addConditionalFormatRule(targetSheetId, {
        ranges: [{ start: target, end: target }],
        condition: { type: "text", operator: "contains", value: "rich" },
        format: { bold: true },
      });
      const dataValidationId = engine.addListDataValidationRule(targetSheetId, {
        ranges: [{ start: target, end: target }],
        values: ["rich target"],
        invalidBehavior: "warn",
      });
      expect(conditionalFormatId).not.toBeNull();
      expect(dataValidationId).not.toBeNull();
      const session = new SpreadsheetSession(engine);
      prepareSmallCopy(session, sourceSheetId, targetSheetId, source, target);

      expect(session.clipboard.insertCells(shift)).toBe(true);

      expect(engine.getCellData(targetSheetId, target.row, target.col)?.input)
        .toBe("plain copy");
      expect(engine.getDataValidationRule(targetSheetId, target)).toBeNull();
      expect(engine.getSheet(targetSheetId)?.conditionalFormats?.some((rule) => (
        rule.ranges.some((range) => range.start.row === target.row
          && range.end.row === target.row
          && range.start.col === target.col
          && range.end.col === target.col)
      )) ?? false).toBe(false);
      expect(engine.getDataValidationRules(targetSheetId)
        .find((rule) => rule.id === dataValidationId)?.ranges)
        .toEqual([{ start: shifted, end: shifted }]);
      expect(engine.getSheet(targetSheetId)?.conditionalFormats
        ?.find((rule) => rule.id === conditionalFormatId)?.ranges)
        .toEqual([{ start: shifted, end: shifted }]);
    },
  );

  it.each(["down", "right"] as const)(
    "allows a same-sheet %s copy whose live source is shifted by the insertion lane",
    (shift) => {
      const engine = new SpreadsheetEngine({ cols: 10, persistence: null, rows: 10 });
      const session = new SpreadsheetSession(engine);
      const sheetId = session.getState().activeSheetId;
      const target = { row: 2, col: 2 };
      const source = shift === "down"
        ? { row: 5, col: 2 }
        : { row: 2, col: 5 };
      const shiftedSource = shift === "down"
        ? { row: 6, col: 2 }
        : { row: 2, col: 6 };
      expect(engine.writeCells([{
        kind: "input",
        sheetId,
        ...source,
        input: "overlapping copy source",
        format: { bold: true },
        note: { author: "Ada", text: "overlap source" },
      }])).toEqual({ ok: true });
      session.selection.setActiveCell(source);
      session.clipboard.copy();
      const clipboardBefore = session.clipboard.getPayload();
      session.selection.setActiveCell(target);

      expect(session.clipboard.insertCells(shift)).toBe(true);

      expect(engine.getCellData(sheetId, target.row, target.col)).toMatchObject({
        input: "overlapping copy source",
        format: { bold: true },
        note: { author: "Ada", text: "overlap source" },
      });
      expect(engine.getCellData(sheetId, shiftedSource.row, shiftedSource.col)).toMatchObject({
        input: "overlapping copy source",
        format: { bold: true },
        note: { author: "Ada", text: "overlap source" },
      });
      expect(session.clipboard.getPayload()).toEqual(clipboardBefore);
    },
  );

  it("leaves the existing Insert Cut Cells branch isolated from reusable copy semantics", () => {
    const harness = createInsertCopyHarness({ scope: "cross-sheet", shift: "down" });
    harness.session.sheets.setActiveSheet(harness.sourceSheetId);
    harness.session.selection.setRange(
      INSERT_COPY_SOURCE_RANGE.start,
      INSERT_COPY_SOURCE_RANGE.end,
    );
    harness.session.clipboard.cut();
    harness.session.sheets.setActiveSheet(harness.targetSheetId);
    harness.session.selection.setActiveCell(INSERT_COPY_TARGET_RANGE.start);

    expect(harness.session.clipboard.insertCells("down")).toBe(true);

    expect(harness.engine.getCellData(harness.targetSheetId, 4, 4)).toMatchObject({
      input: "Source",
      hyperlink: {
        kind: "range",
        sheetId: harness.targetSheetId,
        range: INSERT_COPY_TARGET_RANGE,
      },
      note: { author: "Ada", text: "Source copy note" },
    });
    for (let row = INSERT_COPY_SOURCE_RANGE.start.row;
      row <= INSERT_COPY_SOURCE_RANGE.end.row;
      row += 1) {
      for (let col = INSERT_COPY_SOURCE_RANGE.start.col;
        col <= INSERT_COPY_SOURCE_RANGE.end.col;
        col += 1) {
        expect(harness.engine.getCellData(harness.sourceSheetId, row, col)).toBeUndefined();
      }
    }
    expect(harness.session.clipboard.getPayload()).toBeNull();
    expect(harness.session.clipboard.getOverlayModel()).toEqual({
      hasClipboard: false,
      mode: null,
      visible: false,
    });
  });
});

describe("contiguous Insert Copied Cells rejection atomicity", () => {
  it.each(["down", "right"] as const)(
    "rolls a rejected %s copied validation bundle back exactly",
    (shift) => {
      const engine = new SpreadsheetEngine({ cols: 10, persistence: null, rows: 10 });
      const sourceSheetId = engine.getState().sheetOrder[0]!;
      const targetSheetId = engine.addSheet();
      const target = { row: 3, col: 3 };
      expect(engine.setCellInput(sourceSheetId, 0, 0, "Blocked"))
        .toEqual({ ok: true });
      expect(engine.addListDataValidationRule(sourceSheetId, {
        ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
        values: ["Allowed"],
        allowBlank: false,
        invalidBehavior: "reject",
      })).not.toBeNull();
      expect(engine.setCellInput(targetSheetId, target.row, target.col, "target"))
        .toEqual({ ok: true });
      const session = new SpreadsheetSession(engine);
      prepareSmallCopy(session, sourceSheetId, targetSheetId, { row: 0, col: 0 }, target);

      expectCopyRejectedAtomically(
        engine,
        session,
        () => session.clipboard.insertCells(shift),
      );
      expect(engine.getCellData(sourceSheetId, 0, 0)?.input).toBe("Blocked");
      expect(engine.getCellData(targetSheetId, target.row, target.col)?.input)
        .toBe("target");
      expect(session.dataValidation.getFeedbackReadModel()).toMatchObject({
        kind: "error",
        sheetId: targetSheetId,
        coord: target,
      });
      expect(session.clipboard.getOverlayModel()).toEqual({
        hasClipboard: true,
        mode: "copy",
        visible: true,
      });
    },
  );

  it.each(["down", "right"] as const)(
    "rolls a throwing %s persistence rejection back exactly",
    (shift) => {
      let attempts = 0;
      let fail = false;
      const persistence: PersistenceAdapter = {
        load: () => null,
        save: () => {
          attempts += 1;
          if (fail) throw new Error("copy insert persistence failure");
        },
      };
      const engine = new SpreadsheetEngine({ cols: 10, persistence, rows: 10 });
      const sourceSheetId = engine.getState().sheetOrder[0]!;
      const targetSheetId = engine.addSheet();
      const target = { row: 3, col: 3 };
      expect(engine.setCellInput(sourceSheetId, 0, 0, "persisted copy"))
        .toEqual({ ok: true });
      expect(engine.setCellInput(targetSheetId, target.row, target.col, "target"))
        .toEqual({ ok: true });
      const session = new SpreadsheetSession(engine);
      prepareSmallCopy(session, sourceSheetId, targetSheetId, { row: 0, col: 0 }, target);
      attempts = 0;
      fail = true;

      expectCopyRejectedAtomically(
        engine,
        session,
        () => session.clipboard.insertCells(shift),
        "copy insert persistence failure",
      );
      expect(attempts).toBe(1);
      expect(engine.getCellData(sourceSheetId, 0, 0)?.input).toBe("persisted copy");
      expect(engine.getCellData(targetSheetId, target.row, target.col)?.input)
        .toBe("target");
    },
  );

  it.each([{
    shift: "down" as const,
    target: { row: 2, col: 3 },
    overflow: { row: 5, col: 3 },
  }, {
    shift: "right" as const,
    target: { row: 3, col: 2 },
    overflow: { row: 3, col: 5 },
  }])(
    "rejects copied cells shifted $shift through an occupied overflow edge",
    ({ shift, target, overflow }) => {
      const engine = new SpreadsheetEngine({ cols: 6, persistence: null, rows: 6 });
      const sourceSheetId = engine.getState().sheetOrder[0]!;
      const targetSheetId = engine.addSheet();
      expect(engine.setCellInput(sourceSheetId, 0, 0, "copy source"))
        .toEqual({ ok: true });
      expect(engine.setCellInput(targetSheetId, target.row, target.col, "target"))
        .toEqual({ ok: true });
      expect(engine.setCellInput(targetSheetId, overflow.row, overflow.col, "overflow"))
        .toEqual({ ok: true });
      const session = new SpreadsheetSession(engine);
      prepareSmallCopy(session, sourceSheetId, targetSheetId, { row: 0, col: 0 }, target);

      expectCopyRejectedAtomically(
        engine,
        session,
        () => session.clipboard.insertCells(shift),
      );
      expect(engine.getCellData(sourceSheetId, 0, 0)?.input).toBe("copy source");
      expect(engine.getCellData(targetSheetId, overflow.row, overflow.col)?.input)
        .toBe("overflow");
    },
  );

  it.each(([
    ["same-sheet", "down", { row: 2, col: 3 }, { row: 5, col: 3 }],
    ["same-sheet", "right", { row: 3, col: 2 }, { row: 3, col: 5 }],
    ["cross-sheet", "down", { row: 2, col: 3 }, { row: 5, col: 3 }],
    ["cross-sheet", "right", { row: 3, col: 2 }, { row: 3, col: 5 }],
  ] as const).map(([scope, shift, target, overflow]) => ({
    scope,
    shift,
    target,
    overflow,
  })))(
    "$scope rejects copied cells shifted $shift through a protected editable overflow edge",
    ({ scope, shift, target, overflow }) => {
      const engine = new SpreadsheetEngine({ cols: 6, persistence: null, rows: 6 });
      const sourceSheetId = engine.getState().sheetOrder[0]!;
      const targetSheetId = scope === "same-sheet" ? sourceSheetId : engine.addSheet();
      expect(engine.setCellInput(sourceSheetId, 0, 0, "copy source"))
        .toEqual({ ok: true });
      expect(engine.setCellInput(targetSheetId, target.row, target.col, "target lane"))
        .toEqual({ ok: true });
      expect(engine.setWorksheetProtection(targetSheetId, {
        permissions: { insertColumns: true, insertRows: true },
        editableRanges: [{
          name: "Overflow input",
          ranges: [{ start: overflow, end: overflow }],
          access: { kind: "open" },
        }],
      })).toBe(true);
      expect(engine.getCellData(targetSheetId, overflow.row, overflow.col)).toBeUndefined();
      const protectionBefore = engine.getWorksheetProtection(targetSheetId);
      const session = new SpreadsheetSession(engine);
      prepareSmallCopy(session, sourceSheetId, targetSheetId, { row: 0, col: 0 }, target);

      expectCopyRejectedAtomically(
        engine,
        session,
        () => session.clipboard.insertCells(shift),
      );
      expect(engine.getWorksheetProtection(targetSheetId)).toEqual(protectionBefore);
      expect(engine.getCellData(sourceSheetId, 0, 0)?.input).toBe("copy source");
    },
  );

  it.each(
    (["merge", "table", "spill", "pivot"] as const).flatMap((restriction) => (
      (["down", "right"] as const).map((shift) => ({ restriction, shift }))
    )),
  )(
    "rejects a copied $shift lane that would split a $restriction",
    ({ restriction, shift }) => {
      const fixture = createRestrictedCopyFixture(restriction, shift);
      expectCopyRejectedAtomically(
        fixture.engine,
        fixture.session,
        () => fixture.session.clipboard.insertCells(shift),
      );
      fixture.expectFixtureIntact();
    },
  );
});

function prepareSmallCopy(
  session: SpreadsheetSession,
  sourceSheetId: string,
  targetSheetId: string,
  source: { row: number; col: number },
  target: { row: number; col: number },
): void {
  session.sheets.setActiveSheet(sourceSheetId);
  session.selection.setActiveCell(source);
  session.clipboard.copy();
  session.sheets.setActiveSheet(targetSheetId);
  session.selection.setActiveCell(target);
}

function expectCopyRejectedAtomically(
  engine: SpreadsheetEngine,
  session: SpreadsheetSession,
  reject: () => boolean,
  thrownMessage?: string,
): void {
  const documentBefore = engine.createDocumentSnapshot();
  const revisionBefore = engine.getRuntimeRevision();
  const historyBefore = {
    head: session.getState().historyHeadVersion,
    undo: [...session.getState().undoStack],
    redo: [...session.getState().redoStack],
  };
  const clipboardBefore = session.clipboard.getPayload();
  const clipboardOverlayBefore = session.clipboard.getOverlayModel();
  const listener = vi.fn();
  const unsubscribe = engine.subscribe(listener);

  if (thrownMessage) {
    expect(reject).toThrowError(thrownMessage);
  } else {
    expect(reject()).toBe(false);
  }

  unsubscribe();
  expect.soft(engine.createDocumentSnapshot()).toEqual(documentBefore);
  expect.soft(engine.getRuntimeRevision()).toBe(revisionBefore);
  expect.soft(listener).not.toHaveBeenCalled();
  expect.soft(session.getState()).toMatchObject({
    historyHeadVersion: historyBefore.head,
    undoStack: historyBefore.undo,
    redoStack: historyBefore.redo,
    clipboardMode: "copy",
  });
  expect.soft(session.clipboard.getPayload()).toEqual(clipboardBefore);
  expect.soft(session.clipboard.getOverlayModel()).toEqual(clipboardOverlayBefore);
}

function createRestrictedCopyFixture(
  restriction: "merge" | "table" | "spill" | "pivot",
  shift: InsertCopyShift,
): {
  engine: SpreadsheetEngine;
  session: SpreadsheetSession;
  expectFixtureIntact(): void;
} {
  const engine = new SpreadsheetEngine({
    cols: 10,
    persistence: null,
    rows: 10,
    includeDefaultFormulaFunctionPacks: restriction === "spill" ? false : undefined,
    formulaFunctionPacks: restriction === "spill" ? FORMULA_FUNCTION_PACKS : undefined,
  });
  const sourceSheetId = engine.getState().sheetOrder[0]!;
  expect(engine.setCellInput(sourceSheetId, 7, 7, "copy source"))
    .toEqual({ ok: true });
  let targetSheetId = sourceSheetId;
  let target = { row: 1, col: 1 };
  let expectFixtureIntact: () => void;

  if (restriction === "merge") {
    const range = shift === "down"
      ? {
          topLeft: { row: 1, col: 1 },
          bottomRight: { row: 1, col: 2 },
        }
      : {
          topLeft: { row: 1, col: 1 },
          bottomRight: { row: 2, col: 1 },
        };
    expect(engine.mergeRange(targetSheetId, range)).toMatchObject({
      ok: true,
      changed: true,
    });
    expectFixtureIntact = () => {
      expect(engine.getMergeInfo(targetSheetId, target)?.region).toEqual({
        start: range.topLeft,
        end: range.bottomRight,
      });
    };
  } else if (restriction === "table") {
    expect(engine.setCellInput(targetSheetId, 1, 1, "Name")).toEqual({ ok: true });
    expect(engine.setCellInput(targetSheetId, 1, 2, "Value")).toEqual({ ok: true });
    expect(engine.setCellInput(targetSheetId, 2, 1, "Tea")).toEqual({ ok: true });
    expect(engine.setCellInput(targetSheetId, 2, 2, "2")).toEqual({ ok: true });
    const table = engine.createTableFromRange(targetSheetId, {
      topLeft: { row: 1, col: 1 },
      bottomRight: { row: 3, col: 2 },
    });
    if (!table) throw new Error("Expected restricted copy table fixture.");
    target = { row: 2, col: 1 };
    expectFixtureIntact = () => {
      expect(engine.getTable(table.id)?.range).toEqual({
        start: { row: 1, col: 1 },
        end: { row: 3, col: 2 },
      });
    };
  } else if (restriction === "spill") {
    expect(engine.setCellInput(targetSheetId, 0, 1, "=SEQUENCE(2,2)"))
      .toEqual({ ok: true });
    target = { row: 1, col: 1 };
    expect(engine.getCellData(targetSheetId, target.row, target.col)?.spill)
      .toEqual({ kind: "child", anchor: { row: 0, col: 1 } });
    expectFixtureIntact = () => {
      expect(engine.getCellData(targetSheetId, 0, 1)?.spill)
        .toEqual({ kind: "anchor", width: 2, height: 2 });
      expect(engine.getCellData(targetSheetId, 1, 1)?.spill)
        .toEqual({ kind: "child", anchor: { row: 0, col: 1 } });
    };
  } else {
    [["Region", "Sales"], ["East", "10"], ["West", "20"]].forEach(
      (inputs, row) => inputs.forEach((input, col) => {
        expect(engine.setCellInput(sourceSheetId, row, col, input)).toEqual({ ok: true });
      }),
    );
    const session = new SpreadsheetSession(engine);
    session.selection.setRange({ row: 0, col: 0 }, { row: 2, col: 1 });
    const created = session.pivotTables.createFromSelection(undefined, {
      initialFieldPlacement: "automatic",
    });
    if (!created.ok) throw new Error("Expected restricted copy PivotTable fixture.");
    targetSheetId = created.pivotTable.sheetId;
    const region = engine.getPivotTableResultState(created.pivotTable.id)?.region?.range;
    if (!region) throw new Error("Expected restricted copy PivotTable result region.");
    target = {
      row: Math.min(region.end.row, region.start.row + 1),
      col: region.start.col,
    };
    prepareSmallCopy(
      session,
      sourceSheetId,
      targetSheetId,
      { row: 7, col: 7 },
      target,
    );
    return {
      engine,
      session,
      expectFixtureIntact: () => {
        expect(engine.getPivotTableResultState(created.pivotTable.id)?.region?.range)
          .toEqual(region);
      },
    };
  }

  const session = new SpreadsheetSession(engine);
  prepareSmallCopy(session, sourceSheetId, targetSheetId, { row: 7, col: 7 }, target);
  return { engine, session, expectFixtureIntact };
}
