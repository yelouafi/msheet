import {describe, expect, it} from "vitest";
import {createPivotRangeSource} from "@msheet/pivot";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "@msheet/workbook-runtime";
import {parseXlsxWorkbook} from "../index";
import {serializeRuntimeXlsxWorkbook, parseRuntimeXlsxWorkbook} from "../runtime";
import type {XlsxBridgeDocument} from "../xlsx-bridge-document";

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

function sheetByName(document: XlsxBridgeDocument, name: string) {
  const entry = Object.entries(document.sheets).find(([, sheet]) => sheet.name === name);
  if (!entry) throw new Error(`Expected worksheet ${name}.`);
  return { id: entry[0], sheet: entry[1] };
}

type Runtime = ReturnType<typeof createWorkbookRuntime>;
async function commit(runtime: Runtime, command: WorkbookCommand) {
  const result = await runtime.execute(command);
  expect(result.status).toBe("committed");
  if (result.status !== "committed") throw Error(JSON.stringify(result));
  return result;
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

describe("XLSX insert-cut-cells compatibility", () => {
  it.each(INSERT_SHIFTS)(
    "round-trips supported %s owners and preserves formula bindings and reports Bubble label loss",
    async (shift) => {
      const {runtime, document: moved} = await createInsertCutDocument(shift);
      try {
        const before = runtime.snapshot();
        const serialized = await serializeRuntimeXlsxWorkbook(moved);
        const parsed = await parseXlsxWorkbook(serialized.bytes);
        const inputs = sheetByName(parsed.state, "Inputs");
        const report = sheetByName(parsed.state, "Report");
        const audit = sheetByName(parsed.state, "Audit");
        const shiftedRange = shiftedTargetRange(shift);
        const shiftedReference = shift === "down" ? "E8" : "G5";

        expect(moved.sheets["sheet-2"].conditionalFormats?.some(rule => rule.formulaBindings?.length)).toBe(true);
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
        // Export groups equal relative formulas while keeping the moved
        // source's distinct final-row references in a separate run.
        expect(report.sheet.conditionalFormats).toHaveLength(2);
        expect(report.sheet.conditionalFormats!.map(rule => [rule.ranges, rule.condition])).toEqual([
          [[{start: {row: 4, col: 4}, end: {row: 5, col: 5}}],
            {type: "formula", formula: `=E6<>Report!${shiftedReference}`}],
          [[{start: {row: 6, col: 4}, end: {row: 6, col: 5}}],
            {type: "formula", formula: shift === "down" ? "=Inputs!A4<>Report!E10" : "=Inputs!A4<>Report!G7"}],
        ]);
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
        const current = await parseRuntimeXlsxWorkbook(serialized.bytes, {}, {timeZoneOffsetMinutes: 0, time: 1000, randomSeed: 42});
        expect(current.warnings).toEqual([]);
        const loaded = loadWorkbookRuntime(current.document, {}, error => {throw error;});
        expect(loaded.status).toBe("loaded");
        if (loaded.status !== "loaded") throw Error(loaded.message);
        try {
          const snapshot = loaded.runtime.snapshot();
          expect(snapshot.cell(audit.id, {row: 0, col: 0})?.value).toBe("Eastlane-4-4");
          expect(snapshot.cell(report.id, {row: 6, col: 5})?.value).toMatchObject({kind: "error", type: "#VALUE!"});
          expect(snapshot.document()).toEqual(current.document);
          expect(report.sheet.conditionalFormats).toHaveLength(2);
          for (let row = TARGET_RANGE.start.row; row <= TARGET_RANGE.end.row; row++) for (let col = TARGET_RANGE.start.col; col <= TARGET_RANGE.end.col; col++) {
            const expected = before.format("sheet-2", {row, col}).format, actual = snapshot.format(report.id, {row, col}).format;
            expect({bold: actual?.bold, textColor: actual?.textColor}).toEqual({bold: expected?.bold, textColor: expected?.textColor});
          }
          const currentChart = Object.values(current.document.sheetObjects).find(object => object.name === "Insert cut references")!;
          expect(snapshot.chartData(currentChart.id)).not.toBeNull();
        } finally {loaded.runtime.dispose();}
        expect(runtime.snapshot()).toBe(before);
        expect(runtime.snapshot().document()).toEqual(moved);
      } finally {runtime.dispose();}
    },
  );
});
