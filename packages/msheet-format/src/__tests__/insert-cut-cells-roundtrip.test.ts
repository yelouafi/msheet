import {describe, expect, it, vi} from "vitest";
import type {Immutable} from "@msheet/core/owned-data";
import {createPivotRangeSource} from "@msheet/pivot";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type WorkbookDocument} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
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

type Runtime = ReturnType<typeof createWorkbookRuntime>;
async function commit(runtime: Runtime, command: WorkbookCommand) {
  const result = await runtime.execute(command);
  expect(result.status).toBe("committed");
  if (result.status !== "committed") throw Error(JSON.stringify(result));
  return result;
}
function projectSheet(document: Immutable<WorkbookDocument>, id: string) {
  const sheet = document.sheets[id];
  return {...sheet, cells: Object.fromEntries(sheet.cells.map(({row, col, data}) =>
    [row + "," + col, {...data, input: data.content.kind === "formula" ? data.content.formula : data.content.input}]))};
}
async function createInsertCutDocument(shift: InsertShift) {
  let runtime = createWorkbookRuntime({cols: 16, rows: 24}, error => {throw error;});
  const inputSheetId = "sheet-1", reportSheetId = "sheet-2", auditSheetId = "sheet-3";
  const pivotSourceId = "insert-cut-pivot-source";
  try {
    await commit(runtime, {kind: "sheet.rename", sheetId: inputSheetId, name: "Inputs"});
    await commit(runtime, {kind: "sheet.create", name: "Report"});
    await commit(runtime, {kind: "sheet.create", name: "Audit"});
    await commit(runtime, {kind: "cells.write", sheetId: inputSheetId, writes:
      [["Region", "Sales"], ["East", "10"], ["West", "=B2+Report!E5"]]
        .flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
    await commit(runtime, {kind: "cells.annotate", sheetId: inputSheetId, writes: [{row: 0, col: 0,
      hyperlink: {kind: "range", sheetId: inputSheetId, range: SOURCE_RANGE, tooltip: "Moved source block"}}]});
    await commit(runtime, {kind: "cells.write", sheetId: reportSheetId, writes: [4, 5, 6].flatMap(row =>
      [4, 5].map(col => ({row, col, input: "lane-" + row + "-" + col})))});
    await commit(runtime, {kind: "cells.write", sheetId: auditSheetId, writes: [{row: 0, col: 0, input: "=Inputs!A2&Report!E5"}]});
    await commit(runtime, {kind: "name.setRange", sheetId: inputSheetId, name: "MovedBlock", ...SOURCE_RANGE});
    await commit(runtime, {kind: "name.setRange", sheetId: reportSheetId, name: "ShiftedLane", ...TARGET_RANGE});
    await commit(runtime, {kind: "conditionalFormat.create", sheetId: inputSheetId, definition: {ranges: [SOURCE_RANGE],
      condition: {type: "formula", formula: "=A2<>Report!E5"}, format: {bold: true, textColor: "#123456"}}});
    await commit(runtime, {kind: "dataValidation.create", sheetId: inputSheetId, definition: {
      ranges: [SOURCE_RANGE], allowBlank: true, invalidBehavior: "warn", condition: {kind: "list", source: {
        kind: "range", sheetId: inputSheetId, range: {start: {row: 1, col: 0}, end: {row: 2, col: 0}}}}}});
    const document = JSON.parse(JSON.stringify(runtime.snapshot().document()));
    document.pivotSources[pivotSourceId] = createPivotRangeSource({id: pivotSourceId, sheetId: inputSheetId, range: SOURCE_RANGE});
    const loaded = loadWorkbookRuntime(document, {}, error => {throw error;});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(loaded.message);
    runtime.dispose(); runtime = loaded.runtime;
    await commit(runtime, {kind: "pivot.create", sheetId: auditSheetId, name: "PivotTable1", anchor: {row: 10, col: 0},
      source: {kind: "existing", sourceId: pivotSourceId}, definition: {columnFieldIds: [], filters: [], repeatItemLabels: false,
        rowFieldIds: [pivotSourceId + ":field:1"],
        measures: [{caption: "Sum of Sales", id: "sales-sum", sourceFieldId: pivotSourceId + ":field:2", summarizeBy: "sum"}]}});
    await commit(runtime, {kind: "chart.create", definition: {sheetId: auditSheetId, name: "Insert cut references", zIndex: 0,
      anchor: {cell: {row: 2, col: 8}, offsetX: 0, offsetY: 0, width: 420, height: 260},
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

    }});
    expect(runtime.snapshot().object("object-1")?.chart?.categorySource).toEqual({sheetId: reportSheetId,
      range: {start: TARGET_RANGE.start, end: {row: TARGET_RANGE.end.row, col: TARGET_RANGE.start.col}}});
    const before = runtime.snapshot().document();
    const moved = await commit(runtime, {kind: "range.move", sourceSheetId: inputSheetId, targetSheetId: reportSheetId,
      sourceRange: SOURCE_RANGE, targetStart: TARGET_RANGE.start, targetPlacement: {kind: "insertCells", shift}});
    const rules = runtime.snapshot().sheet(reportSheetId).dataValidationRules!;
    expect(rules).toHaveLength(1);
    expect(moved.validation).toEqual([{row: 4, col: 4}, {row: 4, col: 5}, {row: 5, col: 5}, {row: 6, col: 5}]
      .map(coord => ({sheetId: reportSheetId, ...coord, ruleId: rules[0].id, behavior: "warn", constraint: "list", allowedValues: ["East", "West"]})));
    const after = runtime.snapshot().document();
    expect(await runtime.restore(moved.commit.history, "undo")).toMatchObject({status: "committed"});
    expect(runtime.snapshot().document()).toEqual(before);
    expect(await runtime.restore(moved.commit.history, "redo")).toMatchObject({status: "committed"});
    expect(runtime.snapshot().document()).toEqual(after);
    return {runtime, document: after, inputSheetId, reportSheetId, pivotSourceId,
      pivotTableId: Object.keys(after.pivotTables)[0], chartId: "object-1", shiftedRange: shiftedTargetRange(shift)};
  } catch (error) {runtime.dispose(); throw error;}
}

describe("native insert-cut-cells compatibility", () => {
  it.each(INSERT_SHIFTS)("preserves the exact %s insertion graph and owning sheet ids", async shift => {
    const fixture = await createInsertCutDocument(shift);
    try {
      const inputs = projectSheet(fixture.document, fixture.inputSheetId), report = projectSheet(fixture.document, fixture.reportSheetId);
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
      expect(projectSheet(fixture.document, fixture.document.sheetOrder[2]!).cells["0,0"]?.input)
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
