import { describe, expect, it } from "vitest";
import { SpreadsheetEngine } from "@msheet/workbook";
import { SpreadsheetSession } from "../SpreadsheetSession";

function createChartSession(endCol = 2) {
  const engine = new SpreadsheetEngine({
    cols: 8,
    persistence: null,
    rows: 12,
  });
  const session = new SpreadsheetSession(engine);
  const sheetId = session.getState().activeSheetId;
  [
    ["Month", "Revenue", "Cost", "Plan"],
    ["Jan", "10", "4", "12"],
    ["Feb", "15", "6", "18"],
  ].forEach((row, rowIndex) => {
    row.forEach((input, colIndex) => {
      engine.setCellInput(sheetId, rowIndex, colIndex, input);
    });
  });
  session.selection.setRange({ row: 0, col: 0 }, { row: 2, col: endCol });
  const object = session.sheetObjects.createChartFromSelection();
  if (!object) throw new Error("Expected chart object");
  return { engine, object, session, sheetId };
}

describe("sheet object chart session", () => {
  it("exposes centralized combination capabilities in the editor read model", () => {
    const { object, session } = createChartSession();

    expect(session.sheetObjects.getChartEditorReadModel()?.series[0])
      .toMatchObject({
        allowedAxisGroups: ["primary", "secondary"],
        compatibleChartTypes: ["column", "line", "area", "scatter"],
      });

    expect(session.sheetObjects.setChartSeriesType(object.id, 0, "scatter"))
      .not.toBeNull();
    expect(session.sheetObjects.getChartEditorReadModel()?.series[0])
      .toMatchObject({
        allowedAxisGroups: ["secondary"],
        axisGroup: "secondary",
        chartTypeOverride: "scatter",
      });

    expect(session.sheetObjects.setChartType(object.id, "bar")).not.toBeNull();
    expect(session.sheetObjects.getChartEditorReadModel()?.series[0])
      .toMatchObject({
        allowedAxisGroups: ["primary", "secondary"],
        chartTypeOverride: null,
      });
  });

  it("applies granular series and category commands without UI spec assembly", () => {
    const { engine, object, session, sheetId } = createChartSession();

    expect(session.sheetObjects.addChartSeries(object.id, {
      range: {
        start: { row: 1, col: 3 },
        end: { row: 2, col: 3 },
      },
      sheetId,
    }, { name: "Forecast" })).not.toBeNull();
    expect(session.sheetObjects.setChartCategorySource(object.id, {
      range: {
        start: { row: 1, col: 0 },
        end: { row: 2, col: 0 },
      },
      sheetId,
    })).not.toBeNull();
    expect(session.sheetObjects.setChartSeriesName(object.id, 2, {
      kind: "cell",
      source: {
        cell: { row: 0, col: 3 },
        sheetId,
      },
    })).not.toBeNull();
    expect(session.sheetObjects.moveChartSeries(object.id, 2, 1)).not.toBeNull();

    expect(session.sheetObjects.getChartEditorReadModel()).toMatchObject({
      categoryRangeText: "A2:A3",
      series: [
        { name: "Revenue", valuesRangeText: "B2:B3" },
        { name: "Plan", nameRangeText: "D1", valuesRangeText: "D2:D3" },
        { name: "Cost", valuesRangeText: "C2:C3" },
      ],
      seriesCount: 3,
    });

    expect(session.sheetObjects.removeChartSeries(object.id, 2)).not.toBeNull();
    expect(engine.getSheetObject(object.id)?.chart?.series).toHaveLength(2);
    expect(session.sheetObjects.getChartEditorReadModel()?.series)
      .toHaveLength(2);
  });

  it("merges option patches while preserving unrelated chart configuration", () => {
    const { engine, object, session } = createChartSession();

    expect(session.sheetObjects.updateChartAxis(object.id, "primaryValue", {
      maximum: 100,
    })).not.toBeNull();
    expect(session.sheetObjects.updateChartAxis(object.id, "primaryValue", {
      minimum: -10,
    })).not.toBeNull();
    expect(session.sheetObjects.updateChartLegend(object.id, {
      position: "bottom",
    })).not.toBeNull();
    expect(session.sheetObjects.updateChartDisplayOptions(object.id, {
      dataLabels: true,
      showGridlines: false,
    })).not.toBeNull();

    expect(engine.getSheetObject(object.id)?.chart).toMatchObject({
      axes: {
        primaryValue: {
          maximum: 100,
          minimum: -10,
        },
      },
      dataLabels: true,
      legend: { position: "bottom" },
      showGridlines: false,
    });
  });

  it("keeps numeric category values available to scatter rendering", () => {
    const engine = new SpreadsheetEngine({
      cols: 6,
      persistence: null,
      rows: 8,
    });
    const session = new SpreadsheetSession(engine);
    const sheetId = session.getState().activeSheetId;
    [
      ["X", "Y"],
      ["1", "2"],
      ["10", "5"],
      ["1000", "8"],
    ].forEach((row, rowIndex) => {
      row.forEach((input, colIndex) => {
        engine.setCellInput(sheetId, rowIndex, colIndex, input);
      });
    });
    session.selection.setRange({ row: 0, col: 0 }, { row: 3, col: 1 });
    const object = session.sheetObjects.createChartFromSelection();
    if (!object) throw new Error("Expected chart object");

    expect(session.sheetObjects.setChartType(object.id, "scatter")).not.toBeNull();
    expect(session.sheetObjects.getReadModel().chartDataByObjectId[object.id])
      .toMatchObject({
        categories: ["1", "10", "1000"],
        series: [{
          name: "Y",
          values: [2, 5, 8],
        }],
      });
  });

  it("exposes independent X, Y, and size ranges for bubble charts", () => {
    const { object, session, sheetId } = createChartSession();

    expect(session.sheetObjects.setChartType(object.id, "bubble")).not.toBeNull();
    expect(session.sheetObjects.setChartSeriesRange(object.id, 0, "xValues", {
      range: { start: { row: 1, col: 2 }, end: { row: 2, col: 2 } },
      sheetId,
    })).not.toBeNull();
    expect(session.sheetObjects.setChartSeriesRange(object.id, 0, "bubbleSizes", {
      range: { start: { row: 1, col: 3 }, end: { row: 2, col: 3 } },
      sheetId,
    })).not.toBeNull();

    expect(session.sheetObjects.getChartEditorReadModel()?.chartType).toBe("bubble");
    expect(session.sheetObjects.getChartEditorReadModel()?.series[0]).toMatchObject({
        allowedAxisGroups: ["primary"],
        bubbleSizeRangeText: "D2:D3",
        compatibleChartTypes: ["bubble"],
        xValuesRangeText: "C2:C3",
    });
    expect(session.sheetObjects.getReadModel().chartDataByObjectId[object.id]?.series[0])
      .toMatchObject({
        bubbleSizes: [12, 18],
        values: [10, 15],
        xValues: [4, 6],
      });
  });

  it("infers and exposes Bubble roles for label, X, Y, and size columns", () => {
    const { engine, object, session } = createChartSession(3);

    expect(session.sheetObjects.setChartSourceOrientation(object.id, "columns"))
      .not.toBeNull();
    expect(session.sheetObjects.setChartType(object.id, "bubble")).not.toBeNull();
    expect(engine.getSheetObject(object.id)?.chart).toMatchObject({
      type: "bubble",
    });
    expect(engine.getSheetObject(object.id)?.chart?.series).toBeUndefined();
    expect(session.sheetObjects.getReadModel().chartDataByObjectId[object.id])
      .toMatchObject({
        categories: ["Jan", "Feb"],
        series: [{
          bubbleSizes: [12, 18],
          name: "Cost",
          values: [4, 6],
          xValues: [10, 15],
        }],
      });
    expect(session.sheetObjects.getChartEditorReadModel()).toMatchObject({
      series: [{
        bubbleSizeRangeText: "D2:D3",
        name: "Cost",
        valuesRangeText: "C2:C3",
        xValuesRangeText: "B2:B3",
      }],
      seriesCount: 1,
    });

    expect(session.sheetObjects.setChartType(object.id, "column")).not.toBeNull();
    expect(session.sheetObjects.getChartEditorReadModel()?.series.map((series) => series.name))
      .toEqual(["Revenue", "Cost", "Plan"]);
  });

  it("keeps presentation-only series customization when converting to Bubble", () => {
    const { engine, object, session } = createChartSession(3);

    expect(session.sheetObjects.setChartSourceOrientation(object.id, "columns"))
      .not.toBeNull();
    expect(session.sheetObjects.setChartSeriesColor(object.id, 1, "#123456"))
      .not.toBeNull();
    expect(engine.getSheetObject(object.id)?.chart?.series).toHaveLength(3);

    expect(session.sheetObjects.setChartType(object.id, "bubble")).not.toBeNull();
    expect(session.sheetObjects.getReadModel().chartDataByObjectId[object.id])
      .toMatchObject({
        series: [{
          bubbleSizes: [12, 18],
          color: "#123456",
          name: "Cost",
          values: [4, 6],
          xValues: [10, 15],
        }],
      });

    expect(session.sheetObjects.setChartType(object.id, "column")).not.toBeNull();
    expect(session.sheetObjects.getReadModel().chartDataByObjectId[object.id]?.series)
      .toMatchObject([
        { name: "Revenue" },
        { color: "#123456", name: "Cost" },
        { name: "Plan" },
      ]);
  });
});
