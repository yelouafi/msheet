import { describe, expect, it } from "vitest";
import {
  createPivotRangeSource,
  SpreadsheetEngine,
  type PersistedState,
} from "../../index";

function createFixture() {
  let persisted: PersistedState | null = null;
  const persistence = {
    load: () => persisted,
    save: (state: PersistedState) => {
      persisted = structuredClone(state);
    },
  };
  const engine = new SpreadsheetEngine({ cols: 14, persistence, rows: 30 });
  const sourceSheetId = engine.getState().sheetOrder[0]!;
  const reportSheetId = engine.addSheet();
  [
    ["Region", "Product", "Sales"],
    ["East", "Apples", "10"],
    ["East", "Pears", "20"],
    ["West", "Apples", "5"],
  ].forEach((values, row) => {
    values.forEach((value, col) => {
      engine.setCellInput(sourceSheetId, row, col, value);
    });
  });
  const sourceId = "pivot-chart-source";
  engine.addPivotSource(createPivotRangeSource({
    id: sourceId,
    range: { start: { row: 0, col: 0 }, end: { row: 3, col: 2 } },
    sheetId: sourceSheetId,
  }));
  const created = engine.createPivotTable({
    anchor: { row: 2, col: 0 },
    definition: {
      columnFieldIds: [`${sourceId}:field:2`],
      filters: [],
      measures: [{
        caption: "Sum of Sales",
        id: "sales-sum",
        sourceFieldId: `${sourceId}:field:3`,
        summarizeBy: "sum",
      }],
      rowFieldIds: [`${sourceId}:field:1`],
    },
    sheetId: reportSheetId,
    sourceId,
  });
  if (!created.ok) throw new Error("Expected PivotTable creation.");
  return {
    engine,
    persistence,
    pivotTableId: created.pivotTable.id,
    reportSheetId,
    sourceSheetId,
  };
}

describe("PivotChart workbook lifecycle", () => {
  it("projects semantic values without totals and follows refresh and field changes", () => {
    const { engine, pivotTableId, reportSheetId, sourceSheetId } = createFixture();
    const pivotChart = engine.createPivotChartSheetObject(reportSheetId, {
      anchor: { cell: { row: 2, col: 6 }, height: 340, width: 520 },
      pivotTableId,
    });
    if (!pivotChart) throw new Error("Expected PivotChart creation.");

    expect(pivotChart).toMatchObject({
      kind: "chart",
      name: "PivotChart 1",
      chart: {
        pivotChart: true,
        source: { kind: "pivotTableResult", pivotTableId },
      },
    });
    expect(engine.getResolvedChartData(pivotChart.id)).toMatchObject({
      categories: ["East", "West"],
      series: [
        { name: "Apples", values: [10, 5] },
        { name: "Pears", values: [20, null] },
      ],
    });

    engine.setCellInput(sourceSheetId, 1, 2, "15");
    expect(engine.refreshPivotTable(pivotTableId).ok).toBe(true);
    expect(engine.getResolvedChartData(pivotChart.id)?.series[0]?.values)
      .toEqual([15, 5]);

    const pivotTable = engine.getPivotTable(pivotTableId)!;
    expect(engine.updatePivotTableDefinition(pivotTableId, {
      ...pivotTable.definition,
      columnFieldIds: [],
    }).ok).toBe(true);
    expect(engine.getResolvedChartData(pivotChart.id)).toMatchObject({
      categories: ["East", "West"],
      series: [{ name: "Sum of Sales", values: [35, 5] }],
    });
  });

  it("persists its marker and is removed with its PivotTable", () => {
    const { engine, persistence, pivotTableId, reportSheetId } = createFixture();
    const pivotChart = engine.createPivotChartSheetObject(reportSheetId, {
      anchor: { cell: { row: 2, col: 6 } },
      pivotTableId,
    });
    const ordinaryChart = engine.createChartSheetObject(reportSheetId, {
      anchor: { cell: { row: 12, col: 6 } },
      chart: {
        source: {
          kind: "pivotTableResult",
          orientation: "columns",
          pivotTableId,
        },
      },
    });
    if (!pivotChart || !ordinaryChart) throw new Error("Expected chart creation.");

    const restored = new SpreadsheetEngine({
      cols: 14,
      persistence,
      rows: 30,
    });
    expect(restored.getSheetObject(pivotChart.id)?.chart).toMatchObject({
      pivotChart: true,
      source: { kind: "pivotTableResult", pivotTableId },
    });
    expect(restored.removePivotTable(pivotTableId)).toBe(true);
    expect(restored.getSheetObject(pivotChart.id)).toBeUndefined();
    expect(restored.getSheetObject(ordinaryChart.id)?.chart?.source).toMatchObject({
      kind: "pivotTableResult",
      pivotTableId,
    });
    expect(restored.getResolvedChartData(ordinaryChart.id)).toBeNull();
  });

  it("removes PivotCharts hosted elsewhere when the PivotTable sheet is removed", () => {
    const {
      engine,
      pivotTableId,
      reportSheetId,
      sourceSheetId,
    } = createFixture();
    const pivotChart = engine.createPivotChartSheetObject(sourceSheetId, {
      anchor: { cell: { row: 8, col: 5 } },
      pivotTableId,
    });
    if (!pivotChart) throw new Error("Expected PivotChart creation.");

    expect(engine.removeSheet(reportSheetId)).toBe(true);
    expect(engine.getPivotTable(pivotTableId)).toBeUndefined();
    expect(engine.getSheetObject(pivotChart.id)).toBeUndefined();
  });
});
