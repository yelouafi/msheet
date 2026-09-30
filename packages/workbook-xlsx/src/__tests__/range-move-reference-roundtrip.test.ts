import {describe, expect, it, vi} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {serializeRuntimeXlsxWorkbook, parseRuntimeXlsxWorkbook} from "../runtime";
import {parseXlsxWorkbook} from "../index";
import type {XlsxBridgeDocument} from "../xlsx-bridge-document";
vi.mock("@msheet/workbook", () => {throw Error("Range move XLSX tests must use current runtime commands.");});

const SOURCE_RANGE = {
  start: { row: 0, col: 0 },
  end: { row: 3, col: 3 },
} as const;
const TARGET_RANGE = {
  start: { row: 4, col: 3 },
  end: { row: 7, col: 6 },
} as const;

function sheetByName(document: XlsxBridgeDocument, name: string) {
  const entry = Object.entries(document.sheets)
    .find(([, sheet]) => sheet.name === name);
  if (!entry) throw new Error(`Expected worksheet ${name}.`);
  return { id: entry[0], sheet: entry[1] };
}

async function createCrossSheetMovedReferenceDocument() {
  const runtime = createWorkbookRuntime({cols: 14, rows: 16, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, error => {throw error;});
  try {
    const sourceSheetId = "sheet-1", targetSheetId = "sheet-2";
    expect(await runtime.execute({kind: "sheet.rename", sheetId: sourceSheetId, name: "Inputs"})).toMatchObject({status: "committed"});
    expect(await runtime.execute({kind: "sheet.create", name: "Report"})).toMatchObject({status: "committed"});
    expect(await runtime.execute({kind: "cells.write", sheetId: sourceSheetId, writes: [
      ...[["X", "Y", "Size", "Label"], ["1", "10", "25", "North"], ["2", "20", "100", "South"], ["3", "=B2+5", "50", "West"]]
        .flatMap((row, r) => row.map((input, col) => ({row: r, col, input}))),
      {row: 0, col: 7, input: "=SUM(A2:D4)"}, {row: 1, col: 7, input: "Jump to moved block"},
    ]})).toMatchObject({status: "committed"});
    expect(await runtime.execute({kind: "cells.annotate", sheetId: sourceSheetId, writes: [{row: 1, col: 7,
      hyperlink: {kind: "range", sheetId: sourceSheetId, range: SOURCE_RANGE, tooltip: "Moved data"}}]})).toMatchObject({status: "committed"});
    expect(await runtime.execute({kind: "name.setRange", name: "MovedBlock", sheetId: sourceSheetId,
      start: SOURCE_RANGE.start, end: SOURCE_RANGE.end})).toMatchObject({status: "committed"});
    expect(await runtime.execute({kind: "dataValidation.create", sheetId: sourceSheetId, definition: {
      allowBlank: true, invalidBehavior: "reject", ranges: [{start: {row: 2, col: 7}, end: {row: 2, col: 7}}],
      condition: {kind: "list", source: {kind: "range", sheetId: sourceSheetId, range: {start: {row: 1, col: 0}, end: {row: 3, col: 0}}}},
    }})).toMatchObject({status: "committed"});
    const validationRules = runtime.snapshot().document().sheets[sourceSheetId].dataValidationRules!;
    expect(validationRules).toHaveLength(1);
    expect(await runtime.execute({kind: "chart.create", definition: {sheetId: sourceSheetId, name: "Moved references", zIndex: 0,
      anchor: {cell: {row: 6, col: 8}, offsetX: 0, offsetY: 0, width: 420, height: 260},
    chart: {
      type: "bubble",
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

    }})).toMatchObject({status: "committed"});
    expect(await runtime.execute({kind: "range.move", sourceSheetId, targetSheetId, sourceRange: SOURCE_RANGE, targetStart: TARGET_RANGE.start})).toMatchObject({status: "committed"});
    return {runtime, document: runtime.snapshot().document(), sourceSheetId, targetSheetId};
  } catch (error) {runtime.dispose(); throw error;}
}

describe("XLSX contiguous range-move reference compatibility", () => {
  it("round-trips supported cross-sheet owners and reports the exact Bubble label loss", async () => {
    const {runtime, document: moved, sourceSheetId, targetSheetId} = await createCrossSheetMovedReferenceDocument();
    try {
      const before = runtime.snapshot();
      expect(before.cell(sourceSheetId, {row: 0, col: 0})).toBeUndefined();
      const serialized = await serializeRuntimeXlsxWorkbook(moved, {formulaFunctionPacks: FORMULA_FUNCTION_PACKS});
      const parsed = await parseXlsxWorkbook(serialized.bytes);
      const inputs = sheetByName(parsed.state, "Inputs");
      const report = sheetByName(parsed.state, "Report");

      expect(serialized.warnings).toEqual([{
        code: "charts",
        message: "Bubble category labels are not represented by the supported XLSX chart model and were omitted during export.",
        sheetName: "Inputs",
      }]);
      expect(parsed.warnings).toEqual([]);
      expect(inputs.sheet.cells["0,7"]?.input).toBe("=SUM(Report!D6:G8)");
      expect(inputs.sheet.cells["1,7"]?.hyperlink).toEqual({
        kind: "range",
        sheetId: report.id,
        range: TARGET_RANGE,
        tooltip: "Moved data",
      });
      expect(report.sheet.cells["7,4"]?.input).toBe("=E6+5");
      expect(report.sheet.cells["0,0"]).toBeUndefined();

      expect(Object.values(parsed.state.namedRanges ?? {})).toContainEqual(
        expect.objectContaining({
          name: "MovedBlock",
          sheetId: report.id,
          start: TARGET_RANGE.start,
          end: TARGET_RANGE.end,
        }),
      );
      expect(inputs.sheet.dataValidationRules).toEqual([
        expect.objectContaining({
          ranges: [{
            start: { row: 2, col: 7 },
            end: { row: 2, col: 7 },
          }],
          condition: {
            kind: "list",
            source: {
              kind: "range",
              sheetId: report.id,
              range: {
                start: { row: 5, col: 3 },
                end: { row: 7, col: 3 },
              },
            },
          },
        }),
      ]);

      const chartObject = Object.values(parsed.state.sheetObjects ?? {})
        .find((object) => object.name === "Moved references");
      expect(chartObject).toMatchObject({
        kind: "chart",
        sheetId: inputs.id,
        chart: {
          type: "bubble",
          series: [{
            nameSource: { sheetId: report.id, cell: { row: 4, col: 4 } },
            xValuesSource: {
              sheetId: report.id,
              range: {
                start: { row: 5, col: 3 },
                end: { row: 7, col: 3 },
              },
            },
            valuesSource: {
              sheetId: report.id,
              range: {
                start: { row: 5, col: 4 },
                end: { row: 7, col: 4 },
              },
            },
            bubbleSizeSource: {
              sheetId: report.id,
              range: {
                start: { row: 5, col: 5 },
                end: { row: 7, col: 5 },
              },
            },
          }],
        },
      });
      expect(chartObject?.kind === "chart" ? chartObject.chart?.categorySource : null)
        .toBeUndefined();
      const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
      const current = await parseRuntimeXlsxWorkbook(serialized.bytes, options, {time: 1000, randomSeed: 42});
      expect(current.warnings).toEqual([]);
      const loaded = loadWorkbookRuntime(current.document, options, error => {throw error;});
      expect(loaded.status).toBe("loaded");
      if (loaded.status !== "loaded") throw Error(loaded.message);
      try {
        const snapshot = loaded.runtime.snapshot();
        expect(snapshot.cell(report.id, {row: 7, col: 4})?.value).toEqual({kind: "number", value: 15});
        expect(snapshot.cell(inputs.id, {row: 0, col: 7})?.value).toEqual({kind: "number", value: 226});
        const chartId = Object.keys(current.document.sheetObjects)[0];
        const data = snapshot.chartData(chartId);
        expect(data?.series[0].points.map(point => point.x?.numericValue)).toEqual([1, 2, 3]);
        expect(data?.series[0].points.map(point => point.y.numericValue)).toEqual([10, 20, 15]);
        expect(data?.series[0].points.map(point => point.bubbleSize?.numericValue)).toEqual([25, 100, 50]);
        expect(snapshot.document()).toEqual(current.document);
      } finally {loaded.runtime.dispose();}
      expect(runtime.snapshot()).toBe(before);
      expect(runtime.snapshot().document()).toEqual(moved);
      expect(runtime.snapshot().cell(targetSheetId, {row: 7, col: 4})?.input).toBe("=E6+5");
    } finally {runtime.dispose();}
  });
});
