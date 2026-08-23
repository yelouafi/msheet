import { describe, expect, it } from "vitest";
import {
  captureWorkbookCellTransferPayload,
  createPivotRangeSource,
  createWorkbookCellTransferWrite,
  SpreadsheetEngine,
  type WorkbookDocument,
  type WorkbookRangeFillMetadataPlan,
} from "@msheet/workbook";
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

function shiftedTargetRange(shift: InsertShift) {
  return shift === "down"
    ? {
        start: { row: 7, col: 4 },
        end: { row: 9, col: 5 },
      }
    : {
        start: { row: 4, col: 6 },
        end: { row: 6, col: 7 },
      };
}

function shiftedCategoryRange(shift: InsertShift) {
  return shift === "down"
    ? { start: { row: 7, col: 4 }, end: { row: 9, col: 4 } }
    : { start: { row: 4, col: 6 }, end: { row: 6, col: 6 } };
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

interface InsertCutFixture {
  chartId: string;
  document: WorkbookDocument;
  inputSheetId: string;
  pivotSourceId: string;
  pivotTableId: string;
  reportSheetId: string;
  shiftedRange: ReturnType<typeof shiftedTargetRange>;
}

function createInsertCutDocument(shift: InsertShift): InsertCutFixture {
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

  const movedConditionalFormatId = engine.addConditionalFormatRule(inputSheetId, {
    ranges: [SOURCE_RANGE],
    condition: { type: "formula", formula: "=A2<>Report!E5" },
    format: { bold: true, textColor: "#123456" },
  });
  const movedValidationId = engine.addListDataValidationRule(inputSheetId, {
    allowBlank: true,
    invalidBehavior: "warn",
    ranges: [SOURCE_RANGE],
    source: {
      kind: "range",
      sheetId: inputSheetId,
      range: {
        start: { row: 1, col: 0 },
        end: { row: 2, col: 0 },
      },
    },
  });
  if (!movedConditionalFormatId || !movedValidationId) {
    throw new Error("Expected transferable CF and DV fixtures.");
  }
  const sourceConditionalFormat = engine.createDocumentSnapshot().sheets[inputSheetId]?.conditionalFormats
    ?.find((rule) => rule.id === movedConditionalFormatId);
  const sourceValidation = engine.getDataValidationRules(inputSheetId)
    .find((rule) => rule.id === movedValidationId);
  if (!sourceConditionalFormat || !sourceValidation) {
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

  const chart = engine.createChartSheetObject(auditSheetId, {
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
  });
  if (!chart) throw new Error("Expected the chart fixture.");
  expect(engine.getSheetObject(chart.id)?.chart?.categorySource).toEqual({
    sheetId: reportSheetId,
    range: {
      start: TARGET_RANGE.start,
      end: { row: TARGET_RANGE.end.row, col: TARGET_RANGE.start.col },
    },
  });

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
      conditionalFormats: [{ ...sourceConditionalFormat, ranges: [TARGET_RANGE] }],
      dataValidationRules: [{ ...sourceValidation, ranges: [TARGET_RANGE] }],
      targetRanges: [TARGET_RANGE],
    },
    targetPlacement: { kind: "insertCells", shift },
  })).toEqual({
    ok: true,
    warnings: expectedMoveWarnings(reportSheetId),
  });

  return {
    chartId: chart.id,
    document: engine.createWorkbookDocument(),
    inputSheetId,
    pivotSourceId,
    pivotTableId: pivot.pivotTable.id,
    reportSheetId,
    shiftedRange: shiftedTargetRange(shift),
  };
}

describe("native insert-cut-cells compatibility", () => {
  it.each(INSERT_SHIFTS)(
    "preserves the exact %s insertion graph and owning sheet ids",
    (shift) => {
      const fixture = createInsertCutDocument(shift);
      const inputs = fixture.document.sheets[fixture.inputSheetId]!;
      const report = fixture.document.sheets[fixture.reportSheetId]!;
      const shiftedReference = shift === "down" ? "E8" : "G5";

      expect(inputs.cells).toEqual({});
      expect(report.cells["4,4"]).toMatchObject({
        input: "Region",
        hyperlink: {
          kind: "range",
          sheetId: fixture.reportSheetId,
          range: TARGET_RANGE,
          tooltip: "Moved source block",
        },
      });
      expect(report.cells["6,5"]?.input).toBe(`=F6+Report!${shiftedReference}`);
      expect(report.cells[`${fixture.shiftedRange.start.row},${fixture.shiftedRange.start.col}`]
        ?.input).toBe("lane-4-4");
      expect(fixture.document.sheets[fixture.document.sheetOrder[2]!]!.cells["0,0"]?.input)
        .toBe(`=Report!E6&Report!${shiftedReference}`);

      expect(Object.values(fixture.document.namedRanges ?? {})).toEqual(
        expect.arrayContaining([
          expect.objectContaining({
            name: "MovedBlock",
            sheetId: fixture.reportSheetId,
            start: TARGET_RANGE.start,
            end: TARGET_RANGE.end,
          }),
          expect.objectContaining({
            name: "ShiftedLane",
            sheetId: fixture.reportSheetId,
            start: fixture.shiftedRange.start,
            end: fixture.shiftedRange.end,
          }),
        ]),
      );
      expect(report.conditionalFormats).toContainEqual(expect.objectContaining({
        ranges: [TARGET_RANGE],
        condition: {
          type: "formula",
          formula: `=E6<>Report!${shiftedReference}`,
        },
      }));
      expect(report.dataValidationRules).toContainEqual(expect.objectContaining({
        ranges: [TARGET_RANGE],
        condition: {
          kind: "list",
          source: {
            kind: "range",
            sheetId: fixture.reportSheetId,
            range: { start: { row: 5, col: 4 }, end: { row: 6, col: 4 } },
          },
        },
      }));

      expect(fixture.document.pivotSources?.[fixture.pivotSourceId]).toMatchObject({
        kind: "range",
        sheetId: fixture.reportSheetId,
        range: TARGET_RANGE,
      });
      expect(fixture.document.pivotTables?.[fixture.pivotTableId]).toMatchObject({
        sheetId: fixture.document.sheetOrder[2],
        sourceId: fixture.pivotSourceId,
      });
      expect(fixture.document.sheetObjects?.[fixture.chartId]).toMatchObject({
        kind: "chart",
        sheetId: fixture.document.sheetOrder[2],
        chart: {
          source: { sheetId: fixture.reportSheetId, range: TARGET_RANGE },
          categorySource: {
            sheetId: fixture.reportSheetId,
            range: shiftedCategoryRange(shift),
          },
          series: [{
            nameSource: { sheetId: fixture.reportSheetId, cell: { row: 4, col: 5 } },
            xValuesSource: {
              sheetId: fixture.reportSheetId,
              range: { start: { row: 5, col: 4 }, end: { row: 6, col: 4 } },
            },
            valuesSource: {
              sheetId: fixture.reportSheetId,
              range: { start: { row: 5, col: 5 }, end: { row: 6, col: 5 } },
            },
          }],
        },
      });

      const parsed = parseNativeWorkbook(serializeNativeWorkbook(fixture.document));
      expect(parsed.migratedFromVersion).toBeNull();
      expect(parsed.state).toEqual(fixture.document);
    },
  );
});
