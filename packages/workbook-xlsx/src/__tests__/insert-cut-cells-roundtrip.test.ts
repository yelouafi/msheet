import { describe, expect, it } from "vitest";
import {
  captureWorkbookCellTransferPayload,
  createPivotRangeSource,
  createWorkbookCellTransferWrite,
  SpreadsheetEngine,
  type WorkbookDocument,
  type WorkbookRangeFillMetadataPlan,
} from "@msheet/workbook";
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

function shiftedTargetRange(shift: InsertShift) {
  return shift === "down"
    ? { start: { row: 7, col: 4 }, end: { row: 9, col: 5 } }
    : { start: { row: 4, col: 6 }, end: { row: 6, col: 7 } };
}

function emptyMetadataPlan(): WorkbookRangeFillMetadataPlan {
  return {
    borderPatches: [],
    conditionalFormats: [],
    dataValidationRules: [],
    targetCoords: [],
    targetRanges: [],
  };
}

function expectedMoveWarnings(sheetId: string) {
  const invalidCoords = [
    { row: 4, col: 4 },
    { row: 4, col: 5 },
    { row: 5, col: 5 },
    { row: 6, col: 5 },
  ];
  return invalidCoords.map((coord) => ({
    behavior: "warn" as const,
    code: "dataValidationWarning" as const,
    conditionKind: "list" as const,
    coord,
    message: "This value is not in the allowed list: East, West",
    ruleId: "dv-2",
    sheetId,
  }));
}

function sheetByName(document: WorkbookDocument, name: string) {
  const entry = Object.entries(document.sheets).find(([, sheet]) => sheet.name === name);
  if (!entry) throw new Error(`Expected worksheet ${name}.`);
  return { id: entry[0], sheet: entry[1] };
}

function createInsertCutDocument(shift: InsertShift): WorkbookDocument {
  const engine = new SpreadsheetEngine({ cols: 16, persistence: null, rows: 24 });
  const inputSheetId = engine.getState().sheetOrder[0]!;
  expect(engine.renameSheet(inputSheetId, "Inputs")).toBe(true);
  const reportSheetId = engine.addSheet();
  expect(engine.renameSheet(reportSheetId, "Report")).toBe(true);
  const auditSheetId = engine.addSheet();
  expect(engine.renameSheet(auditSheetId, "Audit")).toBe(true);

  [
    ["Region", "Sales"],
    ["East", "10"],
    ["West", "=B2+Report!E5"],
  ].forEach((inputs, row) => inputs.forEach((input, col) => {
    expect(engine.setCellInput(inputSheetId, row, col, input)).toEqual({ ok: true });
  }));
  expect(engine.setCellHyperlink(inputSheetId, 0, 0, {
    kind: "range",
    sheetId: inputSheetId,
    range: SOURCE_RANGE,
    tooltip: "Moved source block",
  })).toBe(true);
  for (let row = TARGET_RANGE.start.row; row <= TARGET_RANGE.end.row; row += 1) {
    for (let col = TARGET_RANGE.start.col; col <= TARGET_RANGE.end.col; col += 1) {
      expect(engine.setCellInput(reportSheetId, row, col, `lane-${row}-${col}`))
        .toEqual({ ok: true });
    }
  }
  expect(engine.setCellInput(auditSheetId, 0, 0, "=Inputs!A2&Report!E5"))
    .toEqual({ ok: true });

  expect(engine.defineNamedRange("MovedBlock", {
    sheetId: inputSheetId,
    start: SOURCE_RANGE.start,
    end: SOURCE_RANGE.end,
  })).toBe(true);
  expect(engine.defineNamedRange("ShiftedLane", {
    sheetId: reportSheetId,
    start: TARGET_RANGE.start,
    end: TARGET_RANGE.end,
  })).toBe(true);
  const conditionalFormatId = engine.addConditionalFormatRule(inputSheetId, {
    ranges: [SOURCE_RANGE],
    condition: { type: "formula", formula: "=A2<>Report!E5" },
    format: { bold: true, textColor: "#123456" },
  });
  const validationId = engine.addListDataValidationRule(inputSheetId, {
    allowBlank: true,
    invalidBehavior: "warn",
    ranges: [SOURCE_RANGE],
    source: {
      kind: "range",
      sheetId: inputSheetId,
      range: { start: { row: 1, col: 0 }, end: { row: 2, col: 0 } },
    },
  });
  const conditionalFormat = engine.createDocumentSnapshot().sheets[inputSheetId]?.conditionalFormats
    ?.find((rule) => rule.id === conditionalFormatId);
  const validation = engine.getDataValidationRules(inputSheetId)
    .find((rule) => rule.id === validationId);
  if (!conditionalFormat || !validation) {
    throw new Error("Expected normalized transferable CF and DV fixtures.");
  }

  const pivotSourceId = "insert-cut-pivot-source";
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
  if (!pivot.ok) throw new Error("Expected the PivotTable fixture.");

  expect(engine.createChartSheetObject(auditSheetId, {
    name: "Insert cut references",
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
  })).not.toBeNull();

  const targetWrites = [];
  for (let row = SOURCE_RANGE.start.row; row <= SOURCE_RANGE.end.row; row += 1) {
    for (let col = SOURCE_RANGE.start.col; col <= SOURCE_RANGE.end.col; col += 1) {
      targetWrites.push(createWorkbookCellTransferWrite(
        {
          sheetId: reportSheetId,
          row: TARGET_RANGE.start.row + row,
          col: TARGET_RANGE.start.col + col,
        },
        captureWorkbookCellTransferPayload(engine.getCellData(inputSheetId, row, col)!),
      ));
    }
  }
  expect(engine.moveRangeBundle({
    sourceRuntimeIdentity: engine.getRuntimeIdentity(),
    sourceRuntimeRevision: engine.getRuntimeRevision(),
    sourceSheetId: inputSheetId,
    targetSheetId: reportSheetId,
    sourceRange: SOURCE_RANGE,
    targetStart: TARGET_RANGE.start,
    targetWrites,
    targetMetadataPlan: {
      ...emptyMetadataPlan(),
      conditionalFormats: [{ ...conditionalFormat, ranges: [TARGET_RANGE] }],
      dataValidationRules: [{ ...validation, ranges: [TARGET_RANGE] }],
      targetRanges: [TARGET_RANGE],
    },
    targetPlacement: { kind: "insertCells", shift },
  })).toEqual({
    ok: true,
    warnings: expectedMoveWarnings(reportSheetId),
  });
  return engine.createWorkbookDocument();
}

describe("XLSX insert-cut-cells compatibility", () => {
  it.each(INSERT_SHIFTS)(
    "round-trips supported %s owners and reports only the exact Bubble label loss",
    async (shift) => {
      const moved = createInsertCutDocument(shift);
      const serialized = await serializeXlsxWorkbook(moved);
      const parsed = await parseXlsxWorkbook(serialized.bytes);
      const inputs = sheetByName(parsed.state, "Inputs");
      const report = sheetByName(parsed.state, "Report");
      const audit = sheetByName(parsed.state, "Audit");
      const shiftedRange = shiftedTargetRange(shift);
      const shiftedReference = shift === "down" ? "E8" : "G5";

      expect(serialized.warnings).toEqual([{
        code: "charts",
        message: "Bubble category labels are not represented by the supported XLSX chart model and were omitted during export.",
        sheetName: "Audit",
      }]);
      expect(parsed.warnings).toEqual([]);
      expect(inputs.sheet.cells).toEqual({});
      expect(report.sheet.cells["4,4"]).toMatchObject({
        input: "Region",
        hyperlink: {
          kind: "range",
          sheetId: report.id,
          range: TARGET_RANGE,
          tooltip: "Moved source block",
        },
      });
      expect(report.sheet.cells["6,5"]?.input)
        .toBe(`=F6+Report!${shiftedReference}`);
      expect(report.sheet.cells[`${shiftedRange.start.row},${shiftedRange.start.col}`]?.input)
        .toBe("lane-4-4");
      expect(audit.sheet.cells["0,0"]?.input)
        .toBe(`=Report!E6&Report!${shiftedReference}`);

      expect(Object.values(parsed.state.namedRanges ?? {})).toEqual(
        expect.arrayContaining([
          expect.objectContaining({
            name: "MovedBlock",
            sheetId: report.id,
            start: TARGET_RANGE.start,
            end: TARGET_RANGE.end,
          }),
          expect.objectContaining({
            name: "ShiftedLane",
            sheetId: report.id,
            start: shiftedRange.start,
            end: shiftedRange.end,
          }),
        ]),
      );
      expect(report.sheet.conditionalFormats).toContainEqual(expect.objectContaining({
        ranges: [TARGET_RANGE],
        condition: { type: "formula", formula: `=E6<>Report!${shiftedReference}` },
      }));
      expect(report.sheet.dataValidationRules).toContainEqual(expect.objectContaining({
        ranges: [TARGET_RANGE],
        condition: {
          kind: "list",
          source: {
            kind: "range",
            sheetId: report.id,
            range: { start: { row: 5, col: 4 }, end: { row: 6, col: 4 } },
          },
        },
      }));

      const pivotSource = Object.values(parsed.state.pivotSources ?? {})
        .find((source) => source.kind === "range");
      expect(pivotSource).toMatchObject({
        kind: "range",
        sheetId: report.id,
        range: TARGET_RANGE,
      });
      expect(Object.values(parsed.state.pivotTables ?? {})).toContainEqual(
        expect.objectContaining({
          sheetId: audit.id,
          sourceId: pivotSource?.id,
          definition: expect.objectContaining({
            rowFieldIds: [expect.stringContaining(":field:1")],
            measures: [expect.objectContaining({ summarizeBy: "sum" })],
          }),
        }),
      );

      const chartObject = Object.values(parsed.state.sheetObjects ?? {})
        .find((object) => object.name === "Insert cut references");
      expect(chartObject).toMatchObject({
        kind: "chart",
        sheetId: audit.id,
        chart: {
          type: "bubble",
          series: [{
            nameSource: { sheetId: report.id, cell: { row: 4, col: 5 } },
            xValuesSource: {
              sheetId: report.id,
              range: { start: { row: 5, col: 4 }, end: { row: 6, col: 4 } },
            },
            valuesSource: {
              sheetId: report.id,
              range: { start: { row: 5, col: 5 }, end: { row: 6, col: 5 } },
            },
          }],
        },
      });
      expect(chartObject?.kind === "chart" ? chartObject.chart?.categorySource : null)
        .toBeUndefined();
    },
  );
});
