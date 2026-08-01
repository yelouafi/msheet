import { describe, expect, it } from "vitest";
import { createPivotRangeSource, SpreadsheetEngine } from "@msheet/workbook";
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
});
