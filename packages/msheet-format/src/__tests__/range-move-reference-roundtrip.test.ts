import {describe, expect, it, vi} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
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

async function createMovedReferenceDocument(scope: MoveScope) {
  const runtime = createWorkbookRuntime({cols: 14, rows: 16}, error => {throw error;});
  try {
    const sourceSheetId = "sheet-1", targetSheetId = scope === "same-sheet" ? sourceSheetId : "sheet-2";
    expect(await runtime.execute({kind: "sheet.rename", sheetId: sourceSheetId, name: "Inputs"})).toMatchObject({status: "committed"});
    if (scope === "cross-sheet") expect(await runtime.execute({kind: "sheet.create", name: "Report"})).toMatchObject({status: "committed"});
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
    const validationId = validationRules[0].id;
    expect(await runtime.execute({kind: "chart.create", definition: {sheetId: sourceSheetId, name: "Moved references", zIndex: 0,
      anchor: {cell: {row: 6, col: 8}, offsetX: 0, offsetY: 0, width: 420, height: 260},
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

    }})).toMatchObject({status: "committed"});
    expect(await runtime.execute({kind: "range.move", sourceSheetId, targetSheetId, sourceRange: SOURCE_RANGE, targetStart: TARGET_RANGE.start})).toMatchObject({status: "committed"});
    return {runtime, document: runtime.snapshot().document(), sourceSheetId, targetSheetId, validationId, chartId: "object-1"};
  } catch (error) {runtime.dispose(); throw error;}
}

describe("native contiguous range-move reference compatibility", () => {
  it.each(MOVE_SCOPES)("%s preserves the exact moved reference graph and sheet ownership", async scope => {
    const fixture = await createMovedReferenceDocument(scope);
    try {
      const source = fixture.document.sheets[fixture.sourceSheetId]!;
      const movedFormulaPrefix = scope === "same-sheet" ? "" : "Report!";
      expect(fixture.runtime.snapshot().cell(fixture.sourceSheetId, {row: 0, col: 7})?.input).toBe(`=SUM(${movedFormulaPrefix}D6:G8)`);
      expect(fixture.runtime.snapshot().cell(fixture.sourceSheetId, {row: 1, col: 7})?.hyperlink).toEqual({
        kind: "range",
        sheetId: fixture.targetSheetId,
        range: TARGET_RANGE,
        tooltip: "Moved data",
      });
      expect(fixture.runtime.snapshot().cell(fixture.targetSheetId, {row: 7, col: 4})?.input)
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


      const adapter = new RuntimeMsheetFormatAdapter({});
      const exported = await adapter.export(fixture.document), imported = await adapter.import(exported.bytes);
      expect(exported.diagnostics).toEqual([]); expect(imported.diagnostics).toEqual([]);
      expect(imported.document).toEqual(fixture.document);
      const loaded = loadWorkbookRuntime(imported.document, {}, error => {throw error;});
      expect(loaded.status).toBe("loaded");
      if (loaded.status !== "loaded") throw Error(loaded.message);
      try {expect(loaded.runtime.snapshot().chartData(fixture.chartId)).toEqual(fixture.runtime.snapshot().chartData(fixture.chartId));}
      finally {loaded.runtime.dispose();}
      expect(fixture.runtime.snapshot().document()).toEqual(fixture.document);
    } finally {fixture.runtime.dispose();}
  });
});
