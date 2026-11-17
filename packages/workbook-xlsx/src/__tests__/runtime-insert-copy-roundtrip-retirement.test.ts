import {getCellBorderStyle} from "@msheet/core/borders";
import type {CellCommentThread} from "@msheet/core/types";
import type {Immutable} from "@msheet/core/owned-data";
import {createWorkbookSession, loadWorkbookSession} from "@msheet/session/runtime";
import {loadWorkbookRuntime, exportWorkbookRangeDocument, importWorkbookRangeDocument, type WorkbookDocument} from "@msheet/workbook-runtime";
import {describe, expect, it, vi} from "vitest";
vi.mock("@msheet/session", () => {throw Error("Use current session entry");});
import {RuntimeWorkbookXlsxAdapter} from "@msheet/workbook-xlsx/runtime";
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

function expectDocumentThreadIdentityUniqueness(document: Immutable<WorkbookDocument>): void {
  const durableIds = Object.values(document.sheets).flatMap((sheet) =>
    sheet.cells.flatMap(({data: cell}) =>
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
  document: Immutable<WorkbookDocument>,
  targetThread: Immutable<CellCommentThread> | undefined,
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
  document: Immutable<WorkbookDocument>,
  thread: Immutable<CellCommentThread> | undefined,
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

function sheetByName(document: Immutable<WorkbookDocument>, name: string) {
  const entry = Object.entries(document.sheets).find(([, sheet]) => sheet.name === name);
  if (!entry) throw new Error(`Expected worksheet ${name}.`);
  return { id: entry[0], sheet: {...entry[1], cells: Object.fromEntries(entry[1].cells.map(({row, col, data}) => [`${row},${col}`, {...data, input: data.content.kind === "formula" ? data.content.formula : data.content.input}]))} };
}

async function createInsertCopyDocument(shift: InsertShift): Promise<Immutable<WorkbookDocument>> {
  let s = createWorkbookSession({rows: 24, cols: 16}, error => {throw error;});
  const inputSheetId = "sheet-1", reportSheetId = "sheet-2", auditSheetId = "sheet-3";
  try {
    await s.execute({kind: "sheet.rename", sheetId: inputSheetId, name: "Inputs"}); await s.createSheet("Report"); await s.createSheet("Audit");
    expect(await s.execute({kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId: inputSheetId, writes: [{row: 0, col: 0, input: "Region"}, {row: 0, col: 1, input: "Sales"}, {row: 1, col: 0, input: "East"}, {row: 1, col: 1, input: "10"}, {row: 2, col: 0, input: "West"}, {row: 2, col: 1, input: "=B2+Report!E5"}]},
      {kind: "cells.format", sheetId: inputSheetId, writes: [{row: 0, col: 0, format: {bgColor: "#dbeafe", bold: true}}, {row: 2, col: 1, format: {italic: true}}]},
      {kind: "cells.annotate", sheetId: inputSheetId, writes: [{row: 0, col: 0, hyperlink: {kind: "range", sheetId: inputSheetId, range: SOURCE_RANGE, tooltip: "Copied source block"}, note: {author: "Ada", text: "Keep the source and copy"}, commentThread: THREAD}]},
      {kind: "cells.borders", sheetId: inputSheetId, writes: [{row: 0, col: 0, side: "top", style: {color: "#2563eb", lineStyle: "dashed", width: 2}}]},
      {kind: "cells.write", sheetId: reportSheetId, writes: [4, 5, 6].flatMap(row => [4, 5].map(col => ({row, col, input: `lane-${row}-${col}`})))},
      {kind: "cells.write", sheetId: auditSheetId, writes: [{row: 0, col: 0, input: "=Inputs!A2&Report!E5"}]},
      {kind: "name.setRange", sheetId: inputSheetId, name: "CopiedBlock", ...SOURCE_RANGE},
      {kind: "name.setRange", sheetId: reportSheetId, name: "ShiftedLane", ...TARGET_RANGE},
      {kind: "conditionalFormat.create", sheetId: inputSheetId, definition: {ranges: [SOURCE_RANGE], condition: {type: "formula", formula: "=A2<>Report!E5"}, format: {bold: true, textColor: "#123456"}}},
      {kind: "dataValidation.create", sheetId: inputSheetId, definition: {allowBlank: true, invalidBehavior: "warn", ranges: [SOURCE_RANGE], condition: {kind: "list", source: {kind: "reference", formula: "=Inputs!$A$2:$A$3"}, formulaAnchor: {row: 0, col: 0}}}},
    ]})).toMatchObject({status: "committed"});
    s.select(inputSheetId, {activeCell: SOURCE_RANGE.start, ranges: [SOURCE_RANGE]}); expect(s.copySelection()).toMatchObject({status: "copied"}); s.selectCell(reportSheetId, TARGET_RANGE.start);
    expect(await s.execute({kind: "session.insertCopiedCells", shift})).toMatchObject({status: "committed"});
    expect(s.snapshot().validationFeedback).toMatchObject({kind: "warning", issue: {sheetId: reportSheetId, ...TARGET_RANGE.start}});
    return s.snapshot().workbook.document();
  } finally {s.dispose();}
}
describe("XLSX Insert Copied Cells compatibility", () => {
  it.each(INSERT_SHIFTS)(
    "round-trips supported %s copy ownership with preserved historical formula conditions",
    async (shift) => {
      const sourceDocument = await createInsertCopyDocument(shift);
      const adapter = new RuntimeWorkbookXlsxAdapter({});
      const serialized = await adapter.export(sourceDocument);
      const parsed = await adapter.import(serialized.bytes);
      const inputs = sheetByName(parsed.document, "Inputs");
      const report = sheetByName(parsed.document, "Report");
      const audit = sheetByName(parsed.document, "Audit");
      const shifted = shiftedTargetRange(shift);
      const shiftedReference = shiftedTargetReference(shift);
      const copiedReference = copiedTargetReference(shift);

      expect(serialized.diagnostics).toEqual([
        {severity: "warning", code: "hyperlinks", message: "Colorless hyperlink fonts retain the supported hyperlink presentation; Excel named hyperlink styles are not preserved."},
        {severity: "warning", code: "unsupported-cell-style", message: "Inherited workbook text colors on separate ordinary fonts were exported as explicit copies of the same raw color specification; later default-spec changes will not reach them."},
      ]);
      expect(parsed.diagnostics).toEqual([{severity: "warning", code: "hyperlinks", message: "Colorless hyperlink fonts retain the supported hyperlink presentation; Excel named hyperlink styles are not preserved."}]);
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
      expectCopiedThreadIdentity(parsed.document, report.sheet.cells["4,4"]?.commentThread);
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

      expect(Object.values(parsed.document.namedRanges ?? {})).toEqual(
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
      expect(report.sheet.conditionalFormats).toHaveLength(1);
      expect(report.sheet.conditionalFormats![0]).toMatchObject({
        ranges: [
          {start: {row: 4, col: 4}, end: {row: 4, col: 4}}, {start: {row: 4, col: 5}, end: {row: 4, col: 5}},
          {start: {row: 5, col: 4}, end: {row: 5, col: 4}}, {start: {row: 5, col: 5}, end: {row: 5, col: 5}},
          {start: {row: 6, col: 4}, end: {row: 6, col: 4}}, {start: {row: 6, col: 5}, end: {row: 6, col: 5}},
        ],
        condition: { type: "formula", formula: `=E6<>Report!${copiedReference}` },
      });
      const original = loadWorkbookRuntime(sourceDocument, {}, () => {}), reopened = loadWorkbookRuntime(parsed.document, {}, () => {});
      if (original.status !== "loaded" || reopened.status !== "loaded") throw Error("Could not compare rule contexts");
      try {
        for (const [name, target, range] of [["Inputs", inputs, SOURCE_RANGE], ["Report", report, TARGET_RANGE]] as const) {
          const sourceId = Object.values(sourceDocument.sheets).find(sheet => sheet.name === name)!.id;
          // The copied historical one-cell runs share one relative formula
          // group; every caller still agrees with native evaluation below.
          expect(target.sheet.conditionalFormats).toHaveLength(1);
          expect(reopened.runtime.snapshot().dataValidation(target.id, range.start)?.list).toEqual({values: ["East", "West"]});
          for (let row = range.start.row; row <= range.end.row; row++) for (let col = range.start.col; col <= range.end.col; col++) {
            const expected = original.runtime.snapshot().format(sourceId, {row, col}).format;
            const actual = reopened.runtime.snapshot().format(target.id, {row, col}).format;
            expect({bold: actual?.bold, textColor: actual?.textColor}).toEqual({bold: expected?.bold, textColor: expected?.textColor});
          }
        }
      } finally {original.runtime.dispose(); reopened.runtime.dispose();}
      expect(inputs.sheet.dataValidationRules).toHaveLength(1);
      expect(report.sheet.dataValidationRules).toHaveLength(1);
      expect(inputs.sheet.dataValidationRules).toContainEqual(expect.objectContaining({
        ranges: [SOURCE_RANGE],
        condition: {
          kind: "list",
          source: {kind: "reference", formula: "=$A$2:$A$3"}, formulaAnchor: {row: 0, col: 0},
        },
      }));
      expect(report.sheet.dataValidationRules).toContainEqual(expect.objectContaining({
        ranges: [TARGET_RANGE],
        condition: {
          kind: "list",
          source: {kind: "reference", formula: "=Inputs!$A$2:$A$3"}, formulaAnchor: {row: 4, col: 4},
        },
      }));
    },
  );

});
it("round-trips a foreign participant collision without XLSX identity warnings", async () => {
  const foreign = createWorkbookSession({rows: 12, cols: 12}, error => {throw error;}), s = createWorkbookSession({rows: 12, cols: 12}, error => {throw error;});
  const id = "sheet-1", a1 = {row: 0, col: 0}, target = {row: 4, col: 4};
  try {
    await foreign.execute({kind: "sheet.rename", sheetId: id, name: "Foreign Source"});
    await s.execute({kind: "sheet.rename", sheetId: id, name: "Report"});
    for (const [session, input, commentThread] of [[foreign, "Foreign threaded cell", FOREIGN_THREAD], [s, "Resident threaded cell", RESIDENT_THREAD]] as const) {
      expect(await session.execute({kind: "workbook.batch", commands: [
        {kind: "cells.write", sheetId: id, writes: [{...a1, input}]},
        {kind: "cells.annotate", sheetId: id, writes: [{...a1, commentThread}]},
      ]})).toMatchObject({status: "committed"});
    }
    await s.execute({kind: "cells.write", sheetId: id, writes: [{...target, input: "target lane"}]});
    const capture = foreign.snapshot().workbook.captureRange(id, {start: a1, end: a1}), exported = exportWorkbookRangeDocument(capture);
    const source = importWorkbookRangeDocument(JSON.parse(JSON.stringify(exported)));
    expect(await s.execute({kind: "range.paste", source, targetSheetId: id, targetStart: target, targetPlacement: {kind: "insertCells", shift: "down"}})).toMatchObject({status: "committed"});
    expect(s.snapshot().workbook.cell(id, a1)?.commentThread).toEqual(RESIDENT_THREAD);
    expect(s.snapshot().workbook.cell(id, {row: 5, col: 4})?.input).toBe("target lane");
    expect(foreign.snapshot().workbook.cell(id, a1)?.commentThread).toEqual(FOREIGN_THREAD);
    expect(exportWorkbookRangeDocument(source)).toEqual(exported);
    const document = s.snapshot().workbook.document();
    expectForeignThreadParticipantRebase(document, s.snapshot().workbook.cell(id, target)?.commentThread);
    const adapter = new RuntimeWorkbookXlsxAdapter({}), serialized = await adapter.export(document), parsed = await adapter.import(serialized.bytes);
    expect(serialized.diagnostics).toEqual([]); expect(parsed.diagnostics).toEqual([]);
    const report = sheetByName(parsed.document, "Report");
    expect(report.sheet.cells["0,0"]?.commentThread).toEqual(RESIDENT_THREAD);
    expect(report.sheet.cells["4,4"]?.input).toBe("Foreign threaded cell");
    expect(report.sheet.cells["5,4"]?.input).toBe("target lane");
    expectForeignThreadParticipantRebase(parsed.document, report.sheet.cells["4,4"]?.commentThread);
    const loaded = loadWorkbookSession(parsed.document, {}, error => {throw error;});
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {expectForeignThreadParticipantRebase(loaded.session.snapshot().workbook.document(), loaded.session.snapshot().workbook.cell(report.id, target)?.commentThread);} finally {loaded.session.dispose();}
  } finally {s.dispose(); foreign.dispose();}
});
