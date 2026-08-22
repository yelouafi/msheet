import { createBorderEdgeKey, getCellBorderStyle } from "@msheet/core/borders";
import type { CellCommentThread } from "@msheet/core/types";
import { SpreadsheetSession } from "@msheet/session";
import {
  createPivotRangeSource,
  SpreadsheetEngine,
  type WorkbookDocument,
} from "@msheet/workbook";
import { describe, expect, it } from "vitest";
import { parseNativeWorkbook, serializeNativeWorkbook } from "../index";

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
    createdAt: "2026-08-22T12:05:00.000Z",
    text: "Reviewed",
  });
  expect(root?.id).not.toBe(SOURCE_ROOT_COMMENT_ID);
  expect(reply?.id).not.toBe(SOURCE_REPLY_COMMENT_ID);
  expect(root?.mentions?.[0]?.id).not.toBe(SOURCE_MENTION_ID);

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
  document: WorkbookDocument;
  inputSheetId: string;
  pivotSourceId: string;
  pivotTableId: string;
  reportSheetId: string;
}

function createInsertCopyDocument(shift: InsertShift): InsertCopyFixture {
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

  const pivotSourceId = "insert-copy-pivot-source";
  expect(engine.addPivotSource(createPivotRangeSource({
    id: pivotSourceId,
    sheetId: inputSheetId,
    range: SOURCE_RANGE,
  }))).not.toBeNull();
  const pivot = engine.createPivotTable({
    anchor: { row: 10, col: 0 },
    definition: {
      columnFieldIds: [],
      filters: [],
      measures: [{
        caption: "Sum of Sales",
        id: "sales-sum",
        sourceFieldId: `${pivotSourceId}:field:2`,
        summarizeBy: "sum",
      }],
      repeatItemLabels: false,
      rowFieldIds: [`${pivotSourceId}:field:1`],
    },
    sheetId: auditSheetId,
    sourceId: pivotSourceId,
  });
  if (!pivot.ok) throw new Error("Expected copied-source PivotTable fixture.");
  const chart = engine.createChartSheetObject(auditSheetId, {
    name: "Insert copy references",
    anchor: { cell: { row: 2, col: 8 }, width: 420, height: 260 },
    chart: {
      type: "bubble",
      source: {
        kind: "range",
        orientation: "columns",
        sheetId: inputSheetId,
        range: SOURCE_RANGE,
      },
      categorySource: {
        sheetId: reportSheetId,
        range: {
          start: TARGET_RANGE.start,
          end: { row: TARGET_RANGE.end.row, col: TARGET_RANGE.start.col },
        },
      },
      series: [{
        nameSource: { sheetId: inputSheetId, cell: { row: 0, col: 1 } },
        xValuesSource: {
          sheetId: inputSheetId,
          range: { start: { row: 1, col: 0 }, end: { row: 2, col: 0 } },
        },
        valuesSource: {
          sheetId: inputSheetId,
          range: { start: { row: 1, col: 1 }, end: { row: 2, col: 1 } },
        },
        bubbleSizeSource: {
          sheetId: inputSheetId,
          range: { start: { row: 1, col: 1 }, end: { row: 2, col: 1 } },
        },
      }],
    },
  });
  if (!chart) throw new Error("Expected copied-source chart fixture.");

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

  return {
    auditSheetId,
    chartId: chart.id,
    document: engine.createWorkbookDocument(),
    inputSheetId,
    pivotSourceId,
    pivotTableId: pivot.pivotTable.id,
    reportSheetId,
  };
}

describe("native Insert Copied Cells compatibility", () => {
  it.each(INSERT_SHIFTS)(
    "preserves exact %s copy ownership and native document roundtrip",
    (shift) => {
      const fixture = createInsertCopyDocument(shift);
      const inputs = fixture.document.sheets[fixture.inputSheetId]!;
      const report = fixture.document.sheets[fixture.reportSheetId]!;
      const audit = fixture.document.sheets[fixture.auditSheetId]!;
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

      const parsed = parseNativeWorkbook(serializeNativeWorkbook(fixture.document));
      expect(parsed.migratedFromVersion).toBeNull();
      expect(parsed.state).toEqual(fixture.document);
    },
  );

  it("round-trips renamed self-qualified copy owners with the live source name", () => {
    const engine = new SpreadsheetEngine({ cols: 12, persistence: null, rows: 12 });
    const sheetId = engine.getState().sheetOrder[0]!;
    expect(engine.renameSheet(sheetId, "Copy Origin")).toBe(true);
    const source = { row: 0, col: 0 };
    const sourcePeer = { row: 0, col: 1 };
    const target = { row: 4, col: 4 };
    const targetPeer = { row: 4, col: 5 };
    const sourceRange = { start: source, end: sourcePeer };
    const targetRange = { start: target, end: targetPeer };
    const authoredFormula = "='Copy Origin'!E5";
    expect(engine.writeCells([{
      kind: "input",
      sheetId,
      ...source,
      input: authoredFormula,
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
      ranges: [sourceRange],
      condition: { type: "formula", formula: `${authoredFormula}>0` },
      format: { bold: true },
    })).not.toBeNull();
    expect(engine.addCustomFormulaDataValidationRule(sheetId, {
      ranges: [{ start: source, end: source }],
      formula: `${authoredFormula}>0`,
      formulaAnchor: source,
      invalidBehavior: "allow",
    })).not.toBeNull();
    expect(engine.addNumericDataValidationRule(sheetId, {
      ranges: [{ start: sourcePeer, end: sourcePeer }],
      mode: "wholeNumber",
      operator: "greaterThan",
      operand: { kind: "formula", formula: authoredFormula },
      formulaAnchor: sourcePeer,
      invalidBehavior: "allow",
    })).not.toBeNull();

    const session = new SpreadsheetSession(engine);
    session.selection.setRange(source, sourcePeer);
    session.clipboard.copy();
    expect(session.clipboard.getPayload()?.clipboard.sourceSheetName)
      .toBe("Copy Origin");
    expect(engine.renameSheet(sheetId, "Renamed Origin")).toBe(true);
    session.selection.setActiveCell(target);
    expect(session.clipboard.insertCells("down")).toBe(true);

    const document = engine.createWorkbookDocument();
    const sheet = document.sheets[sheetId]!;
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

    const parsed = parseNativeWorkbook(serializeNativeWorkbook(document));
    expect(parsed.migratedFromVersion).toBeNull();
    expect(parsed.state).toEqual(document);
  });
});
