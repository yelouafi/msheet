import {getCellBorderStyle} from "@msheet/core/borders";
import type {CellCommentThread} from "@msheet/core/types";
import type {Immutable} from "@msheet/core/owned-data";
import {createPivotRangeSource} from "@msheet/pivot";
import {createWorkbookSession, loadWorkbookSession} from "@msheet/session/runtime";
import type {WorkbookDocument} from "@msheet/workbook-runtime";
import {describe, expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("@msheet/session", () => {throw Error("Use current session entry");});
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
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
const SOURCE_ROOT_COMMENT_ID = "52222222-2222-4222-8222-222222222222";
const SOURCE_REPLY_COMMENT_ID = "53333333-3333-4333-8333-333333333333";
const SOURCE_MENTION_ID = "54444444-4444-4444-8444-444444444444";
const CANONICAL_UUID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/;
const THREAD: CellCommentThread = {
  persons: [{
    id: "51111111-1111-4111-8111-111111111111",
    displayName: "Ada",
    userId: "ada@example.test",
  }, {
    id: "55555555-5555-4555-8555-555555555555",
    displayName: "Lin",
    providerId: "Microsoft",
  }],
  comments: [{
    id: SOURCE_ROOT_COMMENT_ID,
    personId: "51111111-1111-4111-8111-111111111111",
    createdAt: "2026-08-22T12:00:00.000Z",
    text: "Please ask Lin",
    done: true,
    mentions: [{
      id: SOURCE_MENTION_ID,
      personId: "55555555-5555-4555-8555-555555555555",
      startIndex: 11,
      length: 3,
    }],
  }, {
    id: SOURCE_REPLY_COMMENT_ID,
    parentId: SOURCE_ROOT_COMMENT_ID,
    personId: "55555555-5555-4555-8555-555555555555",
    createdAt: "2026-08-22T12:05:00.000Z",
    text: "Reviewed",
  }],
};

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
    createdAt: "2026-08-22T12:05:00.000Z",
    text: "Reviewed",
  });
  expect(root?.id).not.toBe(SOURCE_ROOT_COMMENT_ID);
  expect(reply?.id).not.toBe(SOURCE_REPLY_COMMENT_ID);
  expect(root?.mentions?.[0]?.id).not.toBe(SOURCE_MENTION_ID);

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

interface InsertCopyFixture {
  auditSheetId: string;
  chartId: string;
  document: Immutable<WorkbookDocument>;
  inputSheetId: string;
  pivotSourceId: string;
  pivotTableId: string;
  reportSheetId: string;
}

function projectSheet(document: Immutable<WorkbookDocument>, id: string) {
  const sheet = document.sheets[id]; return {...sheet, cells: Object.fromEntries(sheet.cells.map(({row, col, data}) => [`${row},${col}`, {...data, input: data.content.kind === "formula" ? data.content.formula : data.content.input}]))};
}
async function roundtrip(document: Immutable<WorkbookDocument>) {
  const adapter = new RuntimeMsheetFormatAdapter({}), exported = await adapter.export(document), imported = await adapter.import(exported.bytes);
  expect(exported.diagnostics).toEqual([]); expect(imported.diagnostics).toEqual([]); expect(imported.document).toEqual(document);
  const loaded = loadWorkbookSession(imported.document, {}, error => {throw error;});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  try {expect(loaded.session.snapshot().workbook.document()).toEqual(document);} finally {loaded.session.dispose();}
}
async function createInsertCopyDocument(shift: InsertShift): Promise<InsertCopyFixture> {
  let s = createWorkbookSession({rows: 24, cols: 16}, error => {throw error;});
  const inputSheetId = "sheet-1", reportSheetId = "sheet-2", auditSheetId = "sheet-3", pivotSourceId = "insert-copy-pivot-source";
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
      {kind: "dataValidation.create", sheetId: inputSheetId, definition: {allowBlank: true, invalidBehavior: "warn", ranges: [SOURCE_RANGE], condition: {kind: "list", source: {kind: "range", sheetId: inputSheetId, range: {start: {row: 1, col: 0}, end: {row: 2, col: 0}}}}}},
    ]})).toMatchObject({status: "committed"});
    const document = JSON.parse(JSON.stringify(s.snapshot().workbook.document()));
    document.pivotSources[pivotSourceId] = createPivotRangeSource({id: pivotSourceId, sheetId: inputSheetId, range: SOURCE_RANGE});
    const loaded = loadWorkbookSession(document, {}, error => {throw error;}); if (loaded.status !== "loaded") throw Error(loaded.message);
    s.dispose(); s = loaded.session;
    expect(await s.execute({kind: "pivot.create", sheetId: auditSheetId, name: "PivotTable1", anchor: {row: 10, col: 0}, source: {kind: "existing", sourceId: pivotSourceId}, definition: {columnFieldIds: [], filters: [], measures: [{caption: "Sum of Sales", id: "sales-sum", sourceFieldId: `${pivotSourceId}:field:2`, summarizeBy: "sum"}], repeatItemLabels: false, rowFieldIds: [`${pivotSourceId}:field:1`]}})).toMatchObject({status: "committed"});
    expect(await s.execute({kind: "chart.create", definition: {sheetId: auditSheetId, name: "Insert copy references", zIndex: 0, anchor: {cell: {row: 2, col: 8}, offsetX: 12, offsetY: 12, width: 420, height: 260}, chart: {type: "bubble", source: {kind: "range", orientation: "columns", sheetId: inputSheetId, range: SOURCE_RANGE}, categorySource: {sheetId: reportSheetId, range: {start: TARGET_RANGE.start, end: {row: 6, col: 4}}}, series: [{nameSource: {sheetId: inputSheetId, cell: {row: 0, col: 1}}, xValuesSource: {sheetId: inputSheetId, range: {start: {row: 1, col: 0}, end: {row: 2, col: 0}}}, valuesSource: {sheetId: inputSheetId, range: {start: {row: 1, col: 1}, end: {row: 2, col: 1}}}, bubbleSizeSource: {sheetId: inputSheetId, range: {start: {row: 1, col: 1}, end: {row: 2, col: 1}}}}]}}})).toMatchObject({status: "committed"});
    s.select(inputSheetId, {activeCell: SOURCE_RANGE.start, ranges: [SOURCE_RANGE]}); expect(s.copySelection()).toMatchObject({status: "copied"}); s.selectCell(reportSheetId, TARGET_RANGE.start);
    expect(await s.execute({kind: "session.insertCopiedCells", shift})).toMatchObject({status: "committed"});
    expect(s.snapshot().validationFeedback).toMatchObject({kind: "warning", issue: {sheetId: reportSheetId, ...TARGET_RANGE.start}});
    return {inputSheetId, reportSheetId, auditSheetId, chartId: "object-1", pivotSourceId, pivotTableId: s.snapshot().workbook.pivotReports()[0].id, document: s.snapshot().workbook.document()};
  } finally {s.dispose();}
}
describe("native Insert Copied Cells compatibility", () => {
  it.each(INSERT_SHIFTS)(
    "preserves exact %s copy ownership and native document roundtrip",
    async (shift) => {
      const fixture = await createInsertCopyDocument(shift);
      const inputs = projectSheet(fixture.document, fixture.inputSheetId);
      const report = projectSheet(fixture.document, fixture.reportSheetId);
      const audit = projectSheet(fixture.document, fixture.auditSheetId);
      const shifted = shiftedTargetRange(shift);
      const shiftedReference = shiftedTargetReference(shift);
      const copiedReference = copiedTargetReference(shift);

      expect(inputs.cells["0,0"]).toMatchObject({
        input: "Region",
        hyperlink: {
          kind: "range",
          sheetId: fixture.inputSheetId,
          range: SOURCE_RANGE,
        },
        note: { author: "Ada", text: "Keep the source and copy" },
        commentThread: THREAD,
      });
      expect(inputs.cells["2,1"]?.input).toBe(`=B2+Report!${shiftedReference}`);
      expect(report.cells["4,4"]).toMatchObject({
        input: "Region",
        hyperlink: {
          kind: "range",
          sheetId: fixture.inputSheetId,
          range: SOURCE_RANGE,
        },
        note: { author: "Ada", text: "Keep the source and copy" },
      });
      expectCopiedThreadIdentity(fixture.document, report.cells["4,4"]?.commentThread);
      expect(report.cells["6,5"]?.input).toBe(`=F6+Report!${copiedReference}`);
      expect(report.cells[`${shifted.start.row},${shifted.start.col}`]?.input)
        .toBe("lane-4-4");
      expect(audit.cells["0,0"]?.input).toBe(`=Inputs!A2&Report!${shiftedReference}`);
      expect(getCellBorderStyle(inputs.borderEdges, 0, 0, "top"))
        .toMatchObject({ color: "#2563eb", lineStyle: "dashed", width: 2 });
      expect(getCellBorderStyle(report.borderEdges, 4, 4, "top"))
        .toMatchObject({ color: "#2563eb", lineStyle: "dashed", width: 2 });

      expect(Object.values(fixture.document.namedRanges ?? {})).toEqual(
        expect.arrayContaining([
          expect.objectContaining({
            name: "CopiedBlock",
            sheetId: fixture.inputSheetId,
            start: SOURCE_RANGE.start,
            end: SOURCE_RANGE.end,
          }),
          expect.objectContaining({
            name: "ShiftedLane",
            sheetId: fixture.reportSheetId,
            start: shifted.start,
            end: shifted.end,
          }),
        ]),
      );
      expect(inputs.conditionalFormats).toContainEqual(expect.objectContaining({
        ranges: [SOURCE_RANGE],
        condition: { type: "formula", formula: `=A2<>Report!${shiftedReference}` },
      }));
      expect(report.conditionalFormats).toContainEqual(expect.objectContaining({
        ranges: [TARGET_RANGE],
        condition: { type: "formula", formula: `=E6<>Report!${copiedReference}` },
      }));
      for (const sheet of [inputs, report]) {
        expect(sheet.dataValidationRules).toContainEqual(expect.objectContaining({
          ranges: [sheet === inputs ? SOURCE_RANGE : TARGET_RANGE],
          condition: {
            kind: "list",
            source: {
              kind: "range",
              sheetId: fixture.inputSheetId,
              range: { start: { row: 1, col: 0 }, end: { row: 2, col: 0 } },
            },
          },
        }));
      }
      expect(fixture.document.pivotSources?.[fixture.pivotSourceId]).toMatchObject({
        kind: "range",
        sheetId: fixture.inputSheetId,
        range: SOURCE_RANGE,
      });
      expect(fixture.document.pivotTables?.[fixture.pivotTableId]).toMatchObject({
        sheetId: fixture.auditSheetId,
        sourceId: fixture.pivotSourceId,
      });
      expect(fixture.document.sheetObjects?.[fixture.chartId]).toMatchObject({
        kind: "chart",
        sheetId: fixture.auditSheetId,
        chart: {
          source: { sheetId: fixture.inputSheetId, range: SOURCE_RANGE },
          categorySource: {
            sheetId: fixture.reportSheetId,
            range: {
              start: shifted.start,
              end: { row: shifted.end.row, col: shifted.start.col },
            },
          },
          series: [{
            nameSource: { sheetId: fixture.inputSheetId, cell: { row: 0, col: 1 } },
            xValuesSource: {
              sheetId: fixture.inputSheetId,
              range: { start: { row: 1, col: 0 }, end: { row: 2, col: 0 } },
            },
          }],
        },
      });

      await roundtrip(fixture.document);
    },
  );

});

it("round-trips renamed self-qualified copy owners with the live source name", async () => {
  const s = createWorkbookSession({rows: 12, cols: 12}, error => {throw error;}), sheetId = "sheet-1";
  const source = {row: 0, col: 0}, sourcePeer = {row: 0, col: 1}, target = {row: 4, col: 4}, targetPeer = {row: 4, col: 5};
  const sourceRange = {start: source, end: sourcePeer}, targetRange = {start: target, end: targetPeer}, authoredFormula = "='Copy Origin'!E5";
  try {
    await s.execute({kind: "sheet.rename", sheetId, name: "Copy Origin"});
    expect(await s.execute({kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId, writes: [{...source, input: authoredFormula}, {...sourcePeer, input: "20"}, {...target, input: "10"}, {...targetPeer, input: "lane peer"}]},
      {kind: "conditionalFormat.create", sheetId, definition: {ranges: [sourceRange], condition: {type: "formula", formula: `${authoredFormula}>0`}, format: {bold: true}}},
      {kind: "dataValidation.create", sheetId, definition: {ranges: [{start: source, end: source}], condition: {kind: "customFormula", formula: `${authoredFormula}>0`, formulaAnchor: source}, invalidBehavior: "allow", allowBlank: true}},
      {kind: "dataValidation.create", sheetId, definition: {ranges: [{start: sourcePeer, end: sourcePeer}], condition: {kind: "number", mode: "wholeNumber", operator: "greaterThan", operand: {kind: "formula", formula: authoredFormula}, formulaAnchor: sourcePeer}, invalidBehavior: "allow", allowBlank: true}},
    ]})).toMatchObject({status: "committed"});
    s.select(sheetId, {activeCell: source, ranges: [sourceRange]}); expect(s.copySelection()).toMatchObject({status: "copied"});
    expect(s.exportClipboardDocuments()![0].sheet.name).toBe("Copy Origin");
    await s.execute({kind: "sheet.rename", sheetId, name: "Renamed Origin"}); s.selectCell(sheetId, target);
    expect(await s.execute({kind: "session.insertCopiedCells", shift: "down"})).toMatchObject({status: "committed"});
    const document = s.snapshot().workbook.document(), sheet = projectSheet(document, sheetId);
    expect(sheet.name).toBe("Renamed Origin");
    expect(sheet.cells["0,0"]?.input).toBe("='Renamed Origin'!E6");
    expect(sheet.cells["4,4"]?.input).toBe("='Renamed Origin'!I10");
    expect(sheet.cells["5,4"]?.input).toBe("10");
    expect(sheet.cells["5,5"]?.input).toBe("lane peer");
    expect(sheet.conditionalFormats).toEqual(expect.arrayContaining([
      expect.objectContaining({
        ranges: [sourceRange],
        condition: { type: "formula", formula: "='Renamed Origin'!E6>0" },
      }),
      expect.objectContaining({
        ranges: [targetRange],
        condition: { type: "formula", formula: "='Renamed Origin'!I10>0" },
      }),
    ]));
    expect(sheet.dataValidationRules).toEqual(expect.arrayContaining([
      expect.objectContaining({
        ranges: [{ start: source, end: source }],
        condition: {
          kind: "customFormula",
          formula: "='Renamed Origin'!E6>0",
          formulaAnchor: source,
        },
      }),
      expect.objectContaining({
        ranges: [{ start: target, end: target }],
        condition: {
          kind: "customFormula",
          formula: "='Renamed Origin'!I10>0",
          formulaAnchor: target,
        },
      }),
      expect.objectContaining({
        ranges: [{ start: sourcePeer, end: sourcePeer }],
        condition: expect.objectContaining({
          kind: "number",
          operand: { kind: "formula", formula: "='Renamed Origin'!E6" },
          formulaAnchor: sourcePeer,
        }),
      }),
      expect.objectContaining({
        ranges: [{ start: targetPeer, end: targetPeer }],
        condition: expect.objectContaining({
          kind: "number",
          operand: { kind: "formula", formula: "='Renamed Origin'!I10" },
          formulaAnchor: targetPeer,
        }),
      }),
    ]));

    await roundtrip(document);
  } finally {s.dispose();}
});
