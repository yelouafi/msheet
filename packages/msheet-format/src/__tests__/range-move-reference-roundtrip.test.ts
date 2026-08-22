import { describe, expect, it } from "vitest";
import {
  captureWorkbookCellTransferPayload,
  createWorkbookCellTransferWrite,
  SpreadsheetEngine,
  type WorkbookDocument,
  type WorkbookRangeFillMetadataPlan,
} from "@msheet/workbook";
import { parseNativeWorkbook, serializeNativeWorkbook } from "../index";

type MoveScope = "same-sheet" | "cross-sheet";

const MOVE_SCOPES = ["same-sheet", "cross-sheet"] as const;
const SOURCE_RANGE = {
  start: { row: 0, col: 0 },
  end: { row: 3, col: 3 },
} as const;
const TARGET_RANGE = {
  start: { row: 4, col: 3 },
  end: { row: 7, col: 6 },
} as const;

function emptyMetadataPlan(): WorkbookRangeFillMetadataPlan {
  return {
    borderPatches: [],
    conditionalFormats: [],
    dataValidationRules: [],
    targetCoords: [],
    targetRanges: [],
  };
}

function createMovedReferenceDocument(scope: MoveScope): {
  chartId: string;
  document: WorkbookDocument;
  sourceSheetId: string;
  targetSheetId: string;
  validationId: string;
} {
  const engine = new SpreadsheetEngine({ cols: 14, persistence: null, rows: 16 });
  const sourceSheetId = engine.getState().sheetOrder[0]!;
  expect(engine.renameSheet(sourceSheetId, "Inputs")).toBe(true);
  const targetSheetId = scope === "same-sheet" ? sourceSheetId : engine.addSheet();
  if (scope === "cross-sheet") {
    expect(engine.renameSheet(targetSheetId, "Report")).toBe(true);
  }

  [
    ["X", "Y", "Size", "Label"],
    ["1", "10", "25", "North"],
    ["2", "20", "100", "South"],
    ["3", "=B2+5", "50", "West"],
  ].forEach((inputs, row) => inputs.forEach((input, col) => {
    expect(engine.setCellInput(sourceSheetId, row, col, input)).toEqual({ ok: true });
  }));
  expect(engine.setCellInput(sourceSheetId, 0, 7, "=SUM(A2:D4)"))
    .toEqual({ ok: true });
  expect(engine.setCellInput(sourceSheetId, 1, 7, "Jump to moved block"))
    .toEqual({ ok: true });
  expect(engine.setCellHyperlink(sourceSheetId, 1, 7, {
    kind: "range",
    sheetId: sourceSheetId,
    range: SOURCE_RANGE,
    tooltip: "Moved data",
  })).toBe(true);
  expect(engine.defineNamedRange("MovedBlock", {
    sheetId: sourceSheetId,
    start: SOURCE_RANGE.start,
    end: SOURCE_RANGE.end,
  })).toBe(true);
  const validationId = engine.addListDataValidationRule(sourceSheetId, {
    allowBlank: true,
    ranges: [{
      start: { row: 2, col: 7 },
      end: { row: 2, col: 7 },
    }],
    source: {
      kind: "range",
      sheetId: sourceSheetId,
      range: {
        start: { row: 1, col: 0 },
        end: { row: 3, col: 0 },
      },
    },
  });
  if (!validationId) throw new Error("Expected the data-validation fixture.");

  const chart = engine.createChartSheetObject(sourceSheetId, {
    name: "Moved references",
    anchor: { cell: { row: 6, col: 8 }, width: 420, height: 260 },
    chart: {
      type: "bubble",
      titleOptions: {
        source: { sheetId: sourceSheetId, cell: { row: 0, col: 0 } },
      },
      axes: {
        primaryCategory: {
          title: { source: { sheetId: sourceSheetId, cell: { row: 0, col: 1 } } },
        },
      },
      source: {
        kind: "range",
        orientation: "columns",
        sheetId: sourceSheetId,
        range: {
          start: { row: 0, col: 0 },
          end: { row: 3, col: 2 },
        },
      },
      categorySource: {
        sheetId: sourceSheetId,
        range: {
          start: { row: 1, col: 3 },
          end: { row: 3, col: 3 },
        },
      },
      series: [{
        nameSource: { sheetId: sourceSheetId, cell: { row: 0, col: 1 } },
        xValuesSource: {
          sheetId: sourceSheetId,
          range: {
            start: { row: 1, col: 0 },
            end: { row: 3, col: 0 },
          },
        },
        valuesSource: {
          sheetId: sourceSheetId,
          range: {
            start: { row: 1, col: 1 },
            end: { row: 3, col: 1 },
          },
        },
        bubbleSizeSource: {
          sheetId: sourceSheetId,
          range: {
            start: { row: 1, col: 2 },
            end: { row: 3, col: 2 },
          },
        },
      }],
    },
  });
  if (!chart) throw new Error("Expected the chart fixture.");

  const targetWrites = [];
  for (let row = SOURCE_RANGE.start.row; row <= SOURCE_RANGE.end.row; row += 1) {
    for (let col = SOURCE_RANGE.start.col; col <= SOURCE_RANGE.end.col; col += 1) {
      targetWrites.push(createWorkbookCellTransferWrite(
        {
          sheetId: targetSheetId,
          row: TARGET_RANGE.start.row + row,
          col: TARGET_RANGE.start.col + col,
        },
        captureWorkbookCellTransferPayload(engine.getCellData(sourceSheetId, row, col)!),
      ));
    }
  }
  expect(engine.moveRangeBundle({
    sourceRuntimeIdentity: engine.getRuntimeIdentity(),
    sourceRuntimeRevision: engine.getRuntimeRevision(),
    sourceSheetId,
    targetSheetId,
    sourceRange: SOURCE_RANGE,
    targetStart: TARGET_RANGE.start,
    targetWrites,
    targetMetadataPlan: emptyMetadataPlan(),
  })).toEqual({ ok: true });

  return {
    chartId: chart.id,
    document: engine.createWorkbookDocument(),
    sourceSheetId,
    targetSheetId,
    validationId,
  };
}

describe("native contiguous range-move reference compatibility", () => {
  it.each(MOVE_SCOPES)(
    "%s preserves the exact moved reference graph and sheet ownership",
    (scope) => {
      const fixture = createMovedReferenceDocument(scope);
      const source = fixture.document.sheets[fixture.sourceSheetId]!;
      const movedFormulaPrefix = scope === "same-sheet" ? "" : "Report!";

      expect(source.cells["0,7"]?.input).toBe(`=SUM(${movedFormulaPrefix}D6:G8)`);
      expect(source.cells["1,7"]?.hyperlink).toEqual({
        kind: "range",
        sheetId: fixture.targetSheetId,
        range: TARGET_RANGE,
        tooltip: "Moved data",
      });
      expect(fixture.document.sheets[fixture.targetSheetId]?.cells["7,4"]?.input)
        .toBe("=E6+5");
      expect(Object.values(fixture.document.namedRanges ?? {})).toContainEqual(
        expect.objectContaining({
          name: "MovedBlock",
          sheetId: fixture.targetSheetId,
          start: TARGET_RANGE.start,
          end: TARGET_RANGE.end,
        }),
      );
      expect(source.dataValidationRules?.find((rule) => rule.id === fixture.validationId))
        .toMatchObject({
          ranges: [{
            start: { row: 2, col: 7 },
            end: { row: 2, col: 7 },
          }],
          condition: {
            kind: "list",
            source: {
              kind: "range",
              sheetId: fixture.targetSheetId,
              range: {
                start: { row: 5, col: 3 },
                end: { row: 7, col: 3 },
              },
            },
          },
        });
      expect(fixture.document.sheetObjects?.[fixture.chartId]).toMatchObject({
        kind: "chart",
        sheetId: fixture.sourceSheetId,
        chart: {
          titleOptions: {
            source: { sheetId: fixture.targetSheetId, cell: { row: 4, col: 3 } },
          },
          categorySource: {
            sheetId: fixture.targetSheetId,
            range: {
              start: { row: 5, col: 6 },
              end: { row: 7, col: 6 },
            },
          },
          series: [{
            xValuesSource: {
              sheetId: fixture.targetSheetId,
              range: {
                start: { row: 5, col: 3 },
                end: { row: 7, col: 3 },
              },
            },
            valuesSource: {
              sheetId: fixture.targetSheetId,
              range: {
                start: { row: 5, col: 4 },
                end: { row: 7, col: 4 },
              },
            },
            bubbleSizeSource: {
              sheetId: fixture.targetSheetId,
              range: {
                start: { row: 5, col: 5 },
                end: { row: 7, col: 5 },
              },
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
