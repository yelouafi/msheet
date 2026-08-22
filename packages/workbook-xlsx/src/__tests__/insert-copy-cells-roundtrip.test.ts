import { createBorderEdgeKey, getCellBorderStyle } from "@msheet/core/borders";
import type { CellCommentThread } from "@msheet/core/types";
import { SpreadsheetSession } from "@msheet/session";
import {
  SpreadsheetEngine,
  type WorkbookDocument,
} from "@msheet/workbook";
import { describe, expect, it } from "vitest";
import { parseXlsxWorkbook, serializeXlsxWorkbook } from "../index";

type InsertShift = "down" | "right";

const INSERT_SHIFTS = ["down", "right"] as const;
const SOURCE_RANGE = {
  start: { row: 0, col: 0 },
  end: { row: 2, col: 1 },
} as const;
const TARGET_RANGE = {
  start: { row: 4, col: 4 },
  end: { row: 6, col: 5 },
} as const;
const SOURCE_ROOT_COMMENT_ID = "62222222-2222-4222-8222-222222222222";
const SOURCE_REPLY_COMMENT_ID = "63333333-3333-4333-8333-333333333333";
const SOURCE_MENTION_ID = "64444444-4444-4444-8444-444444444444";
const COLLIDING_PERSON_ID = "71111111-1111-4111-8111-111111111111";
const FOREIGN_ROOT_COMMENT_ID = "72222222-2222-4222-8222-222222222222";
const FOREIGN_REPLY_COMMENT_ID = "73333333-3333-4333-8333-333333333333";
const FOREIGN_MENTION_ID = "74444444-4444-4444-8444-444444444444";
const CANONICAL_UUID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/;
const THREAD: CellCommentThread = {
  persons: [{
    id: "61111111-1111-4111-8111-111111111111",
    displayName: "Ada",
    userId: "ada@example.test",
  }, {
    id: "65555555-5555-4555-8555-555555555555",
    displayName: "Lin",
    providerId: "Microsoft",
  }],
  comments: [{
    id: SOURCE_ROOT_COMMENT_ID,
    personId: "61111111-1111-4111-8111-111111111111",
    createdAt: "2026-08-22T12:30:00.000Z",
    text: "Please ask Lin",
    done: true,
    mentions: [{
      id: SOURCE_MENTION_ID,
      personId: "65555555-5555-4555-8555-555555555555",
      startIndex: 11,
      length: 3,
    }],
  }, {
    id: SOURCE_REPLY_COMMENT_ID,
    parentId: SOURCE_ROOT_COMMENT_ID,
    personId: "65555555-5555-4555-8555-555555555555",
    createdAt: "2026-08-22T12:35:00.000Z",
    text: "Reviewed",
  }],
};

const FOREIGN_THREAD: CellCommentThread = {
  persons: [{
    id: COLLIDING_PERSON_ID,
    displayName: "Foreign Ada",
    userId: "foreign-ada@example.test",
  }],
  comments: [{
    id: FOREIGN_ROOT_COMMENT_ID,
    personId: COLLIDING_PERSON_ID,
    createdAt: "2026-08-22T13:00:00.000Z",
    text: "Ask Ada",
    mentions: [{
      id: FOREIGN_MENTION_ID,
      personId: COLLIDING_PERSON_ID,
      startIndex: 4,
      length: 3,
    }],
  }, {
    id: FOREIGN_REPLY_COMMENT_ID,
    parentId: FOREIGN_ROOT_COMMENT_ID,
    personId: COLLIDING_PERSON_ID,
    createdAt: "2026-08-22T13:05:00.000Z",
    text: "Reviewed",
    done: true,
  }],
};

const RESIDENT_THREAD: CellCommentThread = {
  persons: [{
    id: COLLIDING_PERSON_ID,
    displayName: "Resident Ada",
    userId: "resident-ada@example.test",
  }],
  comments: [{
    id: "75555555-5555-4555-8555-555555555555",
    personId: COLLIDING_PERSON_ID,
    createdAt: "2026-08-22T12:55:00.000Z",
    text: "Resident thread",
  }],
};

function expectDocumentThreadIdentityUniqueness(document: WorkbookDocument): void {
  const durableIds = Object.values(document.sheets).flatMap((sheet) =>
    Object.values(sheet.cells).flatMap((cell) =>
      cell.commentThread?.comments.flatMap((comment) => [
        comment.id,
        ...(comment.mentions?.map((mention) => mention.id) ?? []),
      ]) ?? []
    )
  );
  expect(durableIds.every((id) => CANONICAL_UUID.test(id))).toBe(true);
  expect(new Set(durableIds).size).toBe(durableIds.length);
}

function expectCopiedThreadIdentity(
  document: WorkbookDocument,
  targetThread: CellCommentThread | undefined,
): void {
  expect(targetThread?.persons).toEqual(THREAD.persons);
  expect(targetThread?.comments).toHaveLength(2);
  const root = targetThread?.comments[0];
  const reply = targetThread?.comments[1];
  expect(root).toMatchObject({
    personId: THREAD.comments[0]!.personId,
    createdAt: THREAD.comments[0]!.createdAt,
    text: "Please ask Lin",
    done: true,
    mentions: [expect.objectContaining({
      personId: THREAD.persons[1]!.id,
      startIndex: 11,
      length: 3,
    })],
  });
  expect(reply).toMatchObject({
    parentId: root?.id,
    personId: THREAD.persons[1]!.id,
    createdAt: "2026-08-22T12:35:00.000Z",
    text: "Reviewed",
  });
  expect(root?.id).not.toBe(SOURCE_ROOT_COMMENT_ID);
  expect(reply?.id).not.toBe(SOURCE_REPLY_COMMENT_ID);
  expect(root?.mentions?.[0]?.id).not.toBe(SOURCE_MENTION_ID);

  expectDocumentThreadIdentityUniqueness(document);
}

function expectForeignThreadParticipantRebase(
  document: WorkbookDocument,
  thread: CellCommentThread | undefined,
): void {
  expect(thread?.persons).toHaveLength(1);
  const personId = thread?.persons[0]?.id;
  expect(personId).toMatch(CANONICAL_UUID);
  expect(personId).not.toBe(COLLIDING_PERSON_ID);
  expect(thread?.persons[0]).toEqual({
    id: personId,
    displayName: "Foreign Ada",
    userId: "foreign-ada@example.test",
  });
  expect(thread?.comments).toHaveLength(2);
  const root = thread?.comments[0];
  const reply = thread?.comments[1];
  expect(root).toMatchObject({
    personId,
    createdAt: "2026-08-22T13:00:00.000Z",
    text: "Ask Ada",
    mentions: [expect.objectContaining({
      personId,
      startIndex: 4,
      length: 3,
    })],
  });
  expect(reply).toMatchObject({
    parentId: root?.id,
    personId,
    createdAt: "2026-08-22T13:05:00.000Z",
    text: "Reviewed",
    done: true,
  });
  expect(root?.id).not.toBe(FOREIGN_ROOT_COMMENT_ID);
  expect(reply?.id).not.toBe(FOREIGN_REPLY_COMMENT_ID);
  expect(root?.mentions?.[0]?.id).not.toBe(FOREIGN_MENTION_ID);
  expectDocumentThreadIdentityUniqueness(document);
}
function shiftedTargetRange(shift: InsertShift) {
  return shift === "down"
    ? { start: { row: 7, col: 4 }, end: { row: 9, col: 5 } }
    : { start: { row: 4, col: 6 }, end: { row: 6, col: 7 } };
}

function shiftedTargetReference(shift: InsertShift): string {
  return shift === "down" ? "E8" : "G5";
}

function copiedTargetReference(shift: InsertShift): string {
  return shift === "down" ? "I12" : "K9";
}

function sheetByName(document: WorkbookDocument, name: string) {
  const entry = Object.entries(document.sheets).find(([, sheet]) => sheet.name === name);
  if (!entry) throw new Error(`Expected worksheet ${name}.`);
  return { id: entry[0], sheet: entry[1] };
}

function createInsertCopyDocument(shift: InsertShift): WorkbookDocument {
  const engine = new SpreadsheetEngine({ cols: 16, persistence: null, rows: 24 });
  const inputSheetId = engine.getState().sheetOrder[0]!;
  expect(engine.renameSheet(inputSheetId, "Inputs")).toBe(true);
  const reportSheetId = engine.addSheet();
  expect(engine.renameSheet(reportSheetId, "Report")).toBe(true);
  const auditSheetId = engine.addSheet();
  expect(engine.renameSheet(auditSheetId, "Audit")).toBe(true);
  const session = new SpreadsheetSession(engine);

  expect(engine.writeCells([{
    kind: "input",
    sheetId: inputSheetId,
    row: 0,
    col: 0,
    input: "Region",
    format: { bgColor: "#dbeafe", bold: true },
    hyperlink: {
      kind: "range",
      sheetId: inputSheetId,
      range: SOURCE_RANGE,
      tooltip: "Copied source block",
    },
    note: { author: "Ada", text: "Keep the source and copy" },
    commentThread: THREAD,
  }, {
    kind: "input",
    sheetId: inputSheetId,
    row: 0,
    col: 1,
    input: "Sales",
  }, {
    kind: "input",
    sheetId: inputSheetId,
    row: 1,
    col: 0,
    input: "East",
  }, {
    kind: "input",
    sheetId: inputSheetId,
    row: 1,
    col: 1,
    input: "10",
  }, {
    kind: "input",
    sheetId: inputSheetId,
    row: 2,
    col: 0,
    input: "West",
  }, {
    kind: "input",
    sheetId: inputSheetId,
    row: 2,
    col: 1,
    input: "=B2+Report!E5",
    formulaMode: "canonical",
    format: { italic: true },
  }])).toEqual({ ok: true });
  expect(engine.patchBorderEdges(inputSheetId, [{
    key: createBorderEdgeKey("horizontal", 0, 0),
    owner: "end",
    style: { color: "#2563eb", lineStyle: "dashed", width: 2 },
  }])).toEqual({ ok: true });
  for (let row = TARGET_RANGE.start.row; row <= TARGET_RANGE.end.row; row += 1) {
    for (let col = TARGET_RANGE.start.col; col <= TARGET_RANGE.end.col; col += 1) {
      expect(engine.setCellInput(reportSheetId, row, col, `lane-${row}-${col}`))
        .toEqual({ ok: true });
    }
  }
  expect(engine.setCellInput(auditSheetId, 0, 0, "=Inputs!A2&Report!E5"))
    .toEqual({ ok: true });
  expect(engine.defineNamedRange("CopiedBlock", {
    sheetId: inputSheetId,
    start: SOURCE_RANGE.start,
    end: SOURCE_RANGE.end,
  })).toBe(true);
  expect(engine.defineNamedRange("ShiftedLane", {
    sheetId: reportSheetId,
    start: TARGET_RANGE.start,
    end: TARGET_RANGE.end,
  })).toBe(true);
  expect(engine.addConditionalFormatRule(inputSheetId, {
    ranges: [SOURCE_RANGE],
    condition: { type: "formula", formula: "=A2<>Report!E5" },
    format: { bold: true, textColor: "#123456" },
  })).not.toBeNull();
  expect(engine.addListDataValidationRule(inputSheetId, {
    allowBlank: true,
    invalidBehavior: "warn",
    ranges: [SOURCE_RANGE],
    source: {
      kind: "range",
      sheetId: inputSheetId,
      range: { start: { row: 1, col: 0 }, end: { row: 2, col: 0 } },
    },
  })).not.toBeNull();

  session.sheets.setActiveSheet(inputSheetId);
  session.selection.setRange(SOURCE_RANGE.start, SOURCE_RANGE.end);
  session.clipboard.copy();
  session.sheets.setActiveSheet(reportSheetId);
  session.selection.setActiveCell(TARGET_RANGE.start);
  expect(session.clipboard.insertCells(shift)).toBe(true);
  expect(session.dataValidation.getFeedbackReadModel()).toEqual({
    kind: "warning",
    message: "This value is not in the allowed list: East, West",
    sheetId: reportSheetId,
    coord: TARGET_RANGE.start,
  });
  return engine.createWorkbookDocument();
}

describe("XLSX Insert Copied Cells compatibility", () => {
  it.each(INSERT_SHIFTS)(
    "round-trips supported %s copy ownership with no compatibility warnings",
    async (shift) => {
      const sourceDocument = createInsertCopyDocument(shift);
      const serialized = await serializeXlsxWorkbook(sourceDocument);
      const parsed = await parseXlsxWorkbook(serialized.bytes);
      const inputs = sheetByName(parsed.state, "Inputs");
      const report = sheetByName(parsed.state, "Report");
      const audit = sheetByName(parsed.state, "Audit");
      const shifted = shiftedTargetRange(shift);
      const shiftedReference = shiftedTargetReference(shift);
      const copiedReference = copiedTargetReference(shift);

      expect(serialized.warnings).toEqual([]);
      expect(parsed.warnings).toEqual([]);
      expect(inputs.sheet.cells["0,0"]).toMatchObject({
        input: "Region",
        hyperlink: {
          kind: "range",
          sheetId: inputs.id,
          range: SOURCE_RANGE,
        },
        note: { author: "Ada", text: "Keep the source and copy" },
        commentThread: THREAD,
      });
      expect(inputs.sheet.cells["2,1"]?.input)
        .toBe(`=B2+Report!${shiftedReference}`);
      expect(report.sheet.cells["4,4"]).toMatchObject({
        input: "Region",
        hyperlink: {
          kind: "range",
          sheetId: inputs.id,
          range: SOURCE_RANGE,
        },
        note: { author: "Ada", text: "Keep the source and copy" },
      });
      expectCopiedThreadIdentity(parsed.state, report.sheet.cells["4,4"]?.commentThread);
      expect(report.sheet.cells["6,5"]?.input)
        .toBe(`=F6+Report!${copiedReference}`);
      expect(report.sheet.cells[`${shifted.start.row},${shifted.start.col}`]?.input)
        .toBe("lane-4-4");
      expect(audit.sheet.cells["0,0"]?.input)
        .toBe(`=Inputs!A2&Report!${shiftedReference}`);
      expect(getCellBorderStyle(inputs.sheet.borderEdges, 0, 0, "top"))
        .toMatchObject({ color: "#2563eb", lineStyle: "dashed", width: 2 });
      expect(getCellBorderStyle(report.sheet.borderEdges, 4, 4, "top"))
        .toMatchObject({ color: "#2563eb", lineStyle: "dashed", width: 2 });

      expect(Object.values(parsed.state.namedRanges ?? {})).toEqual(
        expect.arrayContaining([
          expect.objectContaining({
            name: "CopiedBlock",
            sheetId: inputs.id,
            start: SOURCE_RANGE.start,
            end: SOURCE_RANGE.end,
          }),
          expect.objectContaining({
            name: "ShiftedLane",
            sheetId: report.id,
            start: shifted.start,
            end: shifted.end,
          }),
        ]),
      );
      expect(inputs.sheet.conditionalFormats).toContainEqual(expect.objectContaining({
        ranges: [SOURCE_RANGE],
        condition: { type: "formula", formula: `=A2<>Report!${shiftedReference}` },
      }));
      expect(report.sheet.conditionalFormats).toContainEqual(expect.objectContaining({
        ranges: [TARGET_RANGE],
        condition: { type: "formula", formula: `=E6<>Report!${copiedReference}` },
      }));
      expect(inputs.sheet.dataValidationRules).toContainEqual(expect.objectContaining({
        ranges: [SOURCE_RANGE],
        condition: {
          kind: "list",
          source: {
            kind: "range",
            sheetId: inputs.id,
            range: { start: { row: 1, col: 0 }, end: { row: 2, col: 0 } },
          },
        },
      }));
      expect(report.sheet.dataValidationRules).toContainEqual(expect.objectContaining({
        ranges: [TARGET_RANGE],
        condition: {
          kind: "list",
          source: {
            kind: "range",
            sheetId: inputs.id,
            range: { start: { row: 1, col: 0 }, end: { row: 2, col: 0 } },
          },
        },
      }));
    },
  );

  it("round-trips a foreign participant collision without XLSX identity warnings", async () => {
    const foreignEngine = new SpreadsheetEngine({ cols: 12, persistence: null, rows: 12 });
    const foreignSheetId = foreignEngine.getState().sheetOrder[0]!;
    expect(foreignEngine.renameSheet(foreignSheetId, "Foreign Source")).toBe(true);
    expect(foreignEngine.writeCells([{
      kind: "input",
      sheetId: foreignSheetId,
      row: 0,
      col: 0,
      input: "Foreign threaded cell",
      commentThread: FOREIGN_THREAD,
    }])).toEqual({ ok: true });
    const foreignSession = new SpreadsheetSession(foreignEngine);
    foreignSession.selection.setActiveCell({ row: 0, col: 0 });
    foreignSession.clipboard.copy();
    const foreignPayload = foreignSession.clipboard.getPayload();
    if (!foreignPayload) throw new Error("Expected a foreign clipboard payload.");

    const engine = new SpreadsheetEngine({ cols: 12, persistence: null, rows: 12 });
    const reportSheetId = engine.getState().sheetOrder[0]!;
    expect(engine.renameSheet(reportSheetId, "Report")).toBe(true);
    expect(engine.writeCells([{
      kind: "input",
      sheetId: reportSheetId,
      row: 0,
      col: 0,
      input: "Resident threaded cell",
      commentThread: RESIDENT_THREAD,
    }, {
      kind: "input",
      sheetId: reportSheetId,
      row: 4,
      col: 4,
      input: "target lane",
    }])).toEqual({ ok: true });
    const session = new SpreadsheetSession(engine);
    session.getState().clipboard = structuredClone(foreignPayload.clipboard);
    session.getState().clipboardMode = "copy";
    session.getState().clipboardOverlayVisible = true;
    session.selection.setActiveCell({ row: 4, col: 4 });

    expect(session.clipboard.insertCells("down")).toBe(true);
    expect(engine.getCellData(reportSheetId, 0, 0)?.commentThread)
      .toEqual(RESIDENT_THREAD);
    expect(engine.getCellData(reportSheetId, 5, 4)?.input).toBe("target lane");
    expect(foreignEngine.getCellData(foreignSheetId, 0, 0)?.commentThread)
      .toEqual(FOREIGN_THREAD);
    expect(session.clipboard.getPayload()?.clipboard.cells["0,0"]?.commentThread)
      .toEqual(FOREIGN_THREAD);
    expect(session.clipboard.getOverlayModel()).toEqual({
      hasClipboard: true,
      mode: "copy",
      visible: false,
    });
    const document = engine.createWorkbookDocument();
    expectForeignThreadParticipantRebase(
      document,
      document.sheets[reportSheetId]?.cells["4,4"]?.commentThread,
    );

    const serialized = await serializeXlsxWorkbook(document);
    expect(serialized.warnings).toEqual([]);
    const parsed = await parseXlsxWorkbook(serialized.bytes);
    expect(parsed.warnings).toEqual([]);
    const report = sheetByName(parsed.state, "Report");
    expect(report.sheet.cells["0,0"]?.commentThread).toEqual(RESIDENT_THREAD);
    expect(report.sheet.cells["4,4"]?.input).toBe("Foreign threaded cell");
    expect(report.sheet.cells["5,4"]?.input).toBe("target lane");
    expectForeignThreadParticipantRebase(
      parsed.state,
      report.sheet.cells["4,4"]?.commentThread,
    );
  });
});
