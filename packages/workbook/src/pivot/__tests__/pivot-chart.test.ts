import { describe, expect, it } from "vitest";
import {
  createPivotRangeSource,
  formatPivotMemberValue,
  SpreadsheetEngine,
  type PersistedState,
} from "../../index";
import { numberBackend } from "@msheet/core/numeric";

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
    getPersisted: () => persisted,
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

  it("keeps PivotChart presentation bound to member-path and measure identity", () => {
    const { engine, pivotTableId, reportSheetId } = createFixture();
    const pivotChart = engine.createPivotChartSheetObject(reportSheetId, {
      anchor: { cell: { row: 2, col: 6 } },
      pivotTableId,
    });
    if (!pivotChart) throw new Error("Expected PivotChart creation.");
    const initial = engine.getResolvedChartData(pivotChart.id);
    const apple = initial?.series.find((series) => series.name === "Apples");
    const pear = initial?.series.find((series) => series.name === "Pears");
    if (!apple?.semanticKey || !pear?.semanticKey) {
      throw new Error("Expected stable PivotChart semantic keys.");
    }

    expect(engine.updateChartSpec(pivotChart.id, {
      series: [
        {
          color: "#111111",
          name: "Apple override",
          semanticKey: apple.semanticKey,
          sourceIndex: apple.sourceIndex,
          style: { line: { dash: "dash", width: 7 } },
        },
        {
          axisGroup: "secondary",
          chartType: "line",
          color: "#222222",
          name: "Pear override",
          semanticKey: pear.semanticKey,
          sourceIndex: pear.sourceIndex,
          style: { line: { dash: "dot", width: 3 } },
        },
      ],
    })).not.toBeNull();

    const pivotTable = engine.getPivotTable(pivotTableId)!;
    expect(engine.updatePivotTableDefinition(pivotTableId, {
      ...pivotTable.definition,
      filters: [{
        fieldId: `${pivotTable.sourceId}:field:2`,
        id: "only-pears",
        items: ["Pears"],
        kind: "items",
        mode: "include",
      }],
    }).ok).toBe(true);

    expect(engine.getResolvedChartData(pivotChart.id)?.series).toMatchObject([{
      axisGroup: "secondary",
      chartType: "line",
      color: "#222222",
      name: "Pear override",
      presentationIndex: 1,
      semanticKey: pear.semanticKey,
      sourceIndex: 0,
      values: [20],
    }]);
    expect(engine.getSheetObject(pivotChart.id)?.chart?.series).toMatchObject([
      { name: "Apple override", semanticKey: apple.semanticKey },
      { name: "Pear override", semanticKey: pear.semanticKey },
    ]);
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

  it("rejects semantic PivotChart overrides until explicitly converted", () => {
    const { engine, pivotTableId, reportSheetId, sourceSheetId } = createFixture();
    const pivotChart = engine.createPivotChartSheetObject(reportSheetId, {
      anchor: { cell: { row: 2, col: 6 } },
      pivotTableId,
    });
    if (!pivotChart) throw new Error("Expected PivotChart creation.");

    expect(engine.updateChartSpec(pivotChart.id, {
      categorySource: {
        range: { start: { row: 1, col: 0 }, end: { row: 2, col: 0 } },
        sheetId: sourceSheetId,
      },
    })).toBeNull();
    expect(engine.updateChartSpec(pivotChart.id, {
      series: [{ sourceIndex: 1 }, { sourceIndex: 0 }],
    })).toBeNull();
    expect(engine.updateChartSource(pivotChart.id, {
      kind: "range",
      orientation: "columns",
      range: { start: { row: 0, col: 0 }, end: { row: 3, col: 2 } },
      sheetId: sourceSheetId,
    })).toBeNull();

    expect(engine.updateChartSpec(pivotChart.id, { pivotChart: false }))
      .not.toBeNull();
    expect(engine.updateChartSource(pivotChart.id, {
      kind: "range",
      orientation: "columns",
      range: { start: { row: 0, col: 0 }, end: { row: 3, col: 2 } },
      sheetId: sourceSheetId,
    })).not.toBeNull();
  });

  it("keeps stale PivotChart presentation overrides editable after a field reshape", () => {
    const { engine, pivotTableId, reportSheetId } = createFixture();
    const pivotChart = engine.createPivotChartSheetObject(reportSheetId, {
      anchor: { cell: { row: 2, col: 6 } },
      pivotTableId,
    });
    if (!pivotChart) throw new Error("Expected PivotChart creation.");

    expect(engine.updateChartSpec(pivotChart.id, {
      series: [
        { color: "#4285f4", sourceIndex: 0 },
        { color: "#ea4335", sourceIndex: 1 },
      ],
    })).not.toBeNull();
    const pivotTable = engine.getPivotTable(pivotTableId)!;
    expect(engine.updatePivotTableDefinition(pivotTableId, {
      ...pivotTable.definition,
      columnFieldIds: [],
    }).ok).toBe(true);
    expect(engine.getResolvedChartData(pivotChart.id)?.series).toHaveLength(1);

    expect(engine.updateChartSpec(pivotChart.id, { title: "Reshaped sales" }))
      .toMatchObject({
        chart: {
          series: [
            { color: "#4285f4", sourceIndex: 0 },
            { color: "#ea4335", sourceIndex: 1 },
          ],
          title: "Reshaped sales",
        },
      });
  });

  it("ignores invalid persisted category and series range overrides", () => {
    const {
      engine,
      getPersisted,
      persistence,
      pivotTableId,
      reportSheetId,
      sourceSheetId,
    } = createFixture();
    const pivotChart = engine.createPivotChartSheetObject(reportSheetId, {
      anchor: { cell: { row: 2, col: 6 } },
      pivotTableId,
    });
    if (!pivotChart) throw new Error("Expected PivotChart creation.");
    const persisted = getPersisted();
    const stored = persisted?.sheetObjects?.[pivotChart.id];
    if (!stored || stored.kind !== "chart") throw new Error("Expected persisted chart.");
    stored.chart = {
      ...stored.chart,
      categorySource: {
        range: { start: { row: 1, col: 1 }, end: { row: 3, col: 1 } },
        sheetId: sourceSheetId,
      },
      series: [
        {
          sourceIndex: 1,
          valuesSource: {
            range: { start: { row: 1, col: 2 }, end: { row: 3, col: 2 } },
            sheetId: sourceSheetId,
          },
        },
        { sourceIndex: 0 },
      ],
    };

    const restored = new SpreadsheetEngine({ cols: 14, persistence, rows: 30 });
    expect(restored.getResolvedChartData(pivotChart.id)).toMatchObject({
      categories: ["East", "West"],
      series: [
        { name: "Apples", values: [10, 5] },
        { name: "Pears", values: [20, null] },
      ],
    });
  });

  it("formats semantic category members as dates, currency, percentages, and booleans", () => {
    const engine = new SpreadsheetEngine({ cols: 12, locale: "en-US", rows: 20 });
    const sourceSheetId = engine.getState().sheetOrder[0]!;
    const reportSheetId = engine.addSheet();
    ["Date", "Amount", "Rate", "Active", "Sales"].forEach((value, col) => {
      engine.setCellInput(sourceSheetId, 0, col, value);
    });
    ["2026-01-01", "1234.5", "0.25", "TRUE", "10"].forEach((value, col) => {
      engine.setCellInput(sourceSheetId, 1, col, value);
    });
    engine.formatCells(sourceSheetId, [{ row: 1, col: 1 }], {
      displayFormat: "\"$\"#,##0.00",
    });
    engine.formatCells(sourceSheetId, [{ row: 1, col: 0 }], {
      displayFormat: "yyyy-mm-dd",
    });
    engine.formatCells(sourceSheetId, [{ row: 1, col: 2 }], {
      displayFormat: "0.00%",
    });
    const sourceId = "formatted-pivot-chart-source";
    engine.addPivotSource(createPivotRangeSource({
      id: sourceId,
      range: { start: { row: 0, col: 0 }, end: { row: 1, col: 4 } },
      sheetId: sourceSheetId,
    }));
    const created = engine.createPivotTable({
      anchor: { row: 2, col: 0 },
      definition: {
        columnFieldIds: [],
        filters: [],
        measures: [{
          caption: "Sales",
          id: "sales",
          sourceFieldId: `${sourceId}:field:5`,
          summarizeBy: "sum",
        }],
        rowFieldIds: [1, 2, 3, 4].map((index) => `${sourceId}:field:${index}`),
      },
      sheetId: reportSheetId,
      sourceId,
    });
    if (!created.ok) throw new Error("Expected PivotTable creation.");
    const chart = engine.createPivotChartSheetObject(reportSheetId, {
      anchor: { cell: { row: 2, col: 7 } },
      pivotTableId: created.pivotTable.id,
    });
    if (!chart) throw new Error("Expected PivotChart creation.");

    expect(engine.getResolvedChartData(chart.id)?.categories).toEqual([
      "2026-01-01 / $1,234.50 / 25.00% / TRUE",
    ]);
    expect(formatPivotMemberValue(
      numberBackend.fromNumber(1234.5),
      numberBackend,
      { id: "amount", kind: "number", name: "Amount", displayFormat: "#,##0.00" },
      { decimalSeparator: ",", locale: "fr-FR", thousandsSeparator: "." },
    )).toBe("1.234,50");
  });
});
