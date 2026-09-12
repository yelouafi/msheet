import { describe, expect, it } from "vitest";
import {
  createPivotRangeSource,
} from "@msheet/pivot";
import {
  SpreadsheetEngine,
} from "@msheet/workbook";
import { SpreadsheetSession } from "../SpreadsheetSession";

function createFixture() {
  const engine = new SpreadsheetEngine({ cols: 14, persistence: null, rows: 30 });
  const session = new SpreadsheetSession(engine);
  const sourceSheetId = session.getState().activeSheetId;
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
  const sourceId = "session-pivot-chart-source";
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
  session.sheets.setActiveSheet(reportSheetId);
  session.selection.setActiveCell(created.pivotTable.anchor);
  return {
    engine,
    pivotTableId: created.pivotTable.id,
    productFieldId: `${sourceId}:field:2`,
    regionFieldId: `${sourceId}:field:1`,
    reportSheetId,
    session,
  };
}

describe("PivotChart session", () => {
  it("owns insertion, synchronized field buttons, activation, and history", () => {
    const {
      engine,
      pivotTableId,
      productFieldId,
      regionFieldId,
      reportSheetId,
      session,
    } = createFixture();
    expect(session.sheetObjects.getPivotChartInsertReadModel()).toMatchObject({
      pivotTableId,
      pivotTableName: "PivotTable1",
      command: { kind: "createPivotChart", pivotTableId },
    });
    expect(session.sheetObjects.dispatchCommand(
      session.sheetObjects.getPivotChartInsertReadModel()?.command,
    )).toBe(true);
    const object = engine.getSheetObject("sheet-object-1");
    expect(object?.chart).toMatchObject({
      pivotChart: true,
      source: { kind: "pivotTableResult", pivotTableId },
    });
    expect(session.sheetObjects.getPivotChartReadModel()).toMatchObject({
      fields: [
        { area: "axis", label: "Region" },
        { area: "legend", label: "Product" },
        { area: "values", label: "Sum of Sales" },
      ],
      pivotTableId,
    });

    session.undo();
    expect(engine.getSheetObject("sheet-object-1")).toBeUndefined();
    session.redo();
    expect(engine.getSheetObject("sheet-object-1")?.chart?.pivotChart).toBe(true);

    const pivotTable = engine.getPivotTable(pivotTableId)!;
    expect(engine.updatePivotTableDefinition(pivotTableId, {
      ...pivotTable.definition,
      columnFieldIds: [],
      filters: [{
        fieldId: productFieldId,
        id: "product-filter",
        items: ["Apples"],
        kind: "items",
        mode: "include",
      }],
    }).ok).toBe(true);
    const synchronized = session.sheetObjects.getPivotChartReadModel(
      "sheet-object-1",
    );
    expect(synchronized?.fields).toMatchObject([
      { area: "filters", isFiltered: true, label: "Product" },
      { area: "axis", isFiltered: false, label: "Region" },
      { area: "values", isFiltered: false, label: "Sum of Sales" },
    ]);
    expect(engine.getResolvedChartData("sheet-object-1")).toMatchObject({
      categories: ["East", "West"],
      series: [{ values: [10, 5] }],
    });

    expect(session.sheetObjects.dispatchCommand(
      synchronized?.fields.find((field) => field.id.includes(regionFieldId))
        ?.command,
    )).toBe(true);
    expect(session.getState()).toMatchObject({
      activeSheetId: reportSheetId,
      selectedSheetObjectId: null,
      selection: { activeCell: { row: 2, col: 0 } },
    });
  });

  it("rejects semantic chart-editor mutations while allowing presentation edits", () => {
    const { engine, pivotTableId, reportSheetId, session } = createFixture();
    expect(session.sheetObjects.dispatchCommand(
      session.sheetObjects.getPivotChartInsertReadModel()?.command,
    )).toBe(true);
    const object = engine.getSheetObjects(reportSheetId).find(
      (candidate) => candidate.kind === "chart" && candidate.chart?.pivotChart,
    );
    if (!object || object.kind !== "chart") {
      throw new Error("Expected PivotChart creation.");
    }

    expect(session.sheetObjects.updateChartSource(object.id, undefined)).toBeNull();
    expect(session.sheetObjects.setChartCategorySource(object.id, {
      range: { start: { row: 0, col: 0 }, end: { row: 1, col: 0 } },
      sheetId: reportSheetId,
    })).toBeNull();
    expect(session.sheetObjects.moveChartSeries(object.id, 0, 1)).toBeNull();
    expect(session.sheetObjects.setChartSeriesRange(
      object.id,
      0,
      "values",
      {
        range: { start: { row: 0, col: 0 }, end: { row: 1, col: 0 } },
        sheetId: reportSheetId,
      },
    )).toBeNull();
    expect(session.sheetObjects.setChartTitle(object.id, "Updated PivotChart"))
      .toMatchObject({ chart: { title: "Updated PivotChart" } });
    expect(engine.getSheetObject(object.id)?.chart?.source).toMatchObject({
      kind: "pivotTableResult",
      pivotTableId,
    });
  });

  it("edits a filtered PivotChart survivor by semantic identity with undo and redo", () => {
    const { engine, pivotTableId, productFieldId, reportSheetId, session } = createFixture();
    expect(session.sheetObjects.dispatchCommand(
      session.sheetObjects.getPivotChartInsertReadModel()?.command,
    )).toBe(true);
    const object = engine.getSheetObjects(reportSheetId).find(
      (candidate) => candidate.kind === "chart" && candidate.chart?.pivotChart,
    );
    if (!object || object.kind !== "chart") {
      throw new Error("Expected PivotChart creation.");
    }
    const initial = engine.getResolvedChartData(object.id);
    const apple = initial?.series.find((series) => series.name === "Apples");
    const pear = initial?.series.find((series) => series.name === "Pears");
    if (!apple?.semanticKey || !pear?.semanticKey) {
      throw new Error("Expected PivotChart semantic identities.");
    }

    expect(session.sheetObjects.setChartSeriesColor(object.id, 0, "#111111"))
      .not.toBeNull();
    expect(session.sheetObjects.setChartSeriesColor(object.id, 1, "#222222"))
      .not.toBeNull();
    expect(engine.getSheetObject(object.id)?.chart?.series).toMatchObject([
      { color: "#111111", semanticKey: apple.semanticKey },
      { color: "#222222", semanticKey: pear.semanticKey },
    ]);

    const pivotTable = engine.getPivotTable(pivotTableId)!;
    expect(engine.updatePivotTableDefinition(pivotTableId, {
      ...pivotTable.definition,
      filters: [{
        fieldId: productFieldId,
        id: "only-pears",
        items: ["Pears"],
        kind: "items",
        mode: "include",
      }],
    }).ok).toBe(true);
    expect(engine.getResolvedChartData(object.id)?.series).toMatchObject([{
      color: "#222222",
      semanticKey: pear.semanticKey,
    }]);

    session.sheetObjects.selectObject(object.id);
    expect(session.sheetObjects.getChartEditorReadModel()?.series).toMatchObject([{
      color: "#222222",
      semanticKey: pear.semanticKey,
    }]);
    expect(session.sheetObjects.setChartSeriesName(object.id, 0, {
      kind: "text",
      text: "Filtered Pears",
    })).not.toBeNull();
    expect(engine.getSheetObject(object.id)?.chart?.series).toMatchObject([
      { color: "#111111", semanticKey: apple.semanticKey },
      {
        color: "#222222",
        name: "Filtered Pears",
        semanticKey: pear.semanticKey,
      },
    ]);
    expect(engine.getResolvedChartData(object.id)?.series[0]?.name)
      .toBe("Filtered Pears");

    session.undo();
    expect(engine.getSheetObject(object.id)?.chart?.series).toHaveLength(2);
    expect(engine.getResolvedChartData(object.id)?.series[0]?.name).toBe("Pears");
    session.redo();
    expect(engine.getResolvedChartData(object.id)?.series[0]?.name)
      .toBe("Filtered Pears");
  });
});
