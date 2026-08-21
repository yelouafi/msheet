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

function createBubbleInferenceSession() {
  const engine = new SpreadsheetEngine({
    cols: 8,
    persistence: null,
    rows: 12,
  });
  const session = new SpreadsheetSession(engine);
  const sheetId = session.getState().activeSheetId;
  [
    ["Bank", "Balance", "Cost", "Unique"],
    ["BP", "200000", "167000", "200"],
    ["AWB", "300000", "267000", "400"],
    ["Deel", "262500", "229500", "556"],
  ].forEach((row, rowIndex) => {
    row.forEach((input, colIndex) => {
      engine.setCellInput(sheetId, rowIndex, colIndex, input);
    });
  });
  session.selection.setRange({ row: 0, col: 0 }, { row: 3, col: 3 });
  const object = session.sheetObjects.createChartFromSelection();
  if (!object) throw new Error("Expected chart object");
  expect(session.sheetObjects.setChartType(object.id, "bubble")).not.toBeNull();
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

  it("keeps a source-less cross-sheet Bubble editable while roles are cleared and re-added", () => {
    const engine = new SpreadsheetEngine({
      cols: 8,
      persistence: null,
      rows: 12,
    });
    const session = new SpreadsheetSession(engine);
    const chartSheetId = session.getState().activeSheetId;
    const dataSheetId = engine.addSheet();
    for (const [row, x, y, size] of [
      [0, "1", "10", "100"],
      [1, "2", "20", "200"],
      [2, "3", "30", "300"],
    ] as const) {
      engine.setCellInput(dataSheetId, row, 0, x);
      engine.setCellInput(dataSheetId, row, 1, y);
      engine.setCellInput(dataSheetId, row, 2, size);
    }
    const sizeSource = {
      range: { start: { row: 0, col: 2 }, end: { row: 2, col: 2 } },
      sheetId: dataSheetId,
    };
    const xSource = {
      range: { start: { row: 0, col: 0 }, end: { row: 2, col: 0 } },
      sheetId: dataSheetId,
    };
    const object = engine.createChartSheetObject(chartSheetId, {
      anchor: { cell: { row: 0, col: 4 } },
      chart: {
        series: [{
          bubbleSizeSource: sizeSource,
          name: "Cross-sheet",
          valuesSource: {
            range: { start: { row: 0, col: 1 }, end: { row: 2, col: 1 } },
            sheetId: dataSheetId,
          },
          xValuesSource: xSource,
        }],
        type: "bubble",
      },
    });
    if (!object) throw new Error("Expected chart object");
    expect(session.sheetObjects.selectObject(object.id)).toBe(true);

    expect(session.sheetObjects.setChartSeriesRange(
      object.id,
      0,
      "bubbleSizes",
      undefined,
    )).not.toBeNull();
    expect(session.sheetObjects.getChartEditorReadModel()).toMatchObject({
      series: [{
        bubbleSizeRangeText: "",
        name: "Cross-sheet",
        valuesRangeText: "B1:B3",
        xValuesRangeText: "A1:A3",
      }],
      seriesCount: 1,
    });
    expect(session.sheetObjects.setChartSeriesRange(
      object.id,
      0,
      "bubbleSizes",
      sizeSource,
    )).not.toBeNull();

    expect(session.sheetObjects.setChartSeriesRange(
      object.id,
      0,
      "xValues",
      undefined,
    )).not.toBeNull();
    expect(session.sheetObjects.getChartEditorReadModel()).toMatchObject({
      series: [{
        bubbleSizeRangeText: "C1:C3",
        valuesRangeText: "B1:B3",
        xValuesRangeText: "",
      }],
      seriesCount: 1,
    });
    expect(session.sheetObjects.setChartSeriesRange(
      object.id,
      0,
      "xValues",
      xSource,
    )).not.toBeNull();
    expect(engine.getResolvedChartData(object.id)?.series).toMatchObject([{
      bubbleSizes: [100, 200, 300],
      values: [10, 20, 30],
      xValues: [1, 2, 3],
    }]);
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

  it("infers and materializes Bubble roles for transposed label, X, Y, and size rows", () => {
    const engine = new SpreadsheetEngine({
      cols: 8,
      persistence: null,
      rows: 12,
    });
    const session = new SpreadsheetSession(engine);
    const sheetId = session.getState().activeSheetId;
    [
      ["", "Jan", "Feb", "Mar"],
      ["Revenue", "10", "15", "20"],
      ["Cost", "4", "6", "8"],
      ["Plan", "12", "18", "24"],
    ].forEach((row, rowIndex) => {
      row.forEach((input, colIndex) => {
        engine.setCellInput(sheetId, rowIndex, colIndex, input);
      });
    });
    session.selection.setRange({ row: 0, col: 0 }, { row: 3, col: 3 });
    const object = session.sheetObjects.createChartFromSelection();
    if (!object) throw new Error("Expected chart object");

    expect(session.sheetObjects.setChartSourceOrientation(object.id, "rows"))
      .not.toBeNull();
    expect(session.sheetObjects.setChartType(object.id, "bubble")).not.toBeNull();
    expect(session.sheetObjects.getReadModel().chartDataByObjectId[object.id])
      .toMatchObject({
        categories: ["Jan", "Feb", "Mar"],
        series: [{
          bubbleSizes: [12, 18, 24],
          name: "Cost",
          values: [4, 6, 8],
          xValues: [10, 15, 20],
        }],
      });
    expect(session.sheetObjects.getChartEditorReadModel()).toMatchObject({
      series: [{
        bubbleSizeRangeText: "B4:D4",
        name: "Cost",
        nameRangeText: "A3",
        valuesRangeText: "B3:D3",
        xValuesRangeText: "B2:D2",
      }],
      seriesCount: 1,
    });

    expect(session.sheetObjects.setChartSeriesRange(object.id, 0, "values", {
      range: { start: { row: 2, col: 1 }, end: { row: 2, col: 3 } },
      sheetId,
    })).not.toBeNull();
    expect(engine.getSheetObject(object.id)?.chart?.series).toMatchObject([{
      bubbleSizeSource: {
        range: { start: { row: 3, col: 1 }, end: { row: 3, col: 3 } },
      },
      valuesSource: {
        range: { start: { row: 2, col: 1 }, end: { row: 2, col: 3 } },
      },
      xValuesSource: {
        range: { start: { row: 1, col: 1 }, end: { row: 1, col: 3 } },
      },
    }]);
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

  it("keeps inferred Bubble presentation edits on the Y source series", () => {
    const { engine, object, session } = createChartSession(3);

    expect(session.sheetObjects.setChartSourceOrientation(object.id, "columns"))
      .not.toBeNull();
    expect(session.sheetObjects.setChartSeriesColor(object.id, 0, "#654321"))
      .not.toBeNull();
    expect(session.sheetObjects.setChartType(object.id, "bubble")).not.toBeNull();
    expect(session.sheetObjects.getChartEditorReadModel()?.series[0]?.color)
      .toBe("#4285f4");
    expect(session.sheetObjects.setChartSeriesName(object.id, 0, {
      kind: "text",
      text: "Operating cost",
    })).not.toBeNull();
    expect(session.sheetObjects.setChartSeriesColor(object.id, 0, "#abcdef"))
      .not.toBeNull();
    expect(session.sheetObjects.setChartSeriesStyle(object.id, 0, {
      line: { width: 3 },
    })).not.toBeNull();

    expect(engine.getSheetObject(object.id)?.chart?.series).toEqual([
      { color: "#654321", sourceIndex: 0 },
      {
        color: "#abcdef",
        name: "Operating cost",
        sourceIndex: 1,
        style: { line: { width: 3 } },
      },
      { sourceIndex: 2 },
    ]);
    expect(session.sheetObjects.getReadModel().chartDataByObjectId[object.id])
      .toMatchObject({
        series: [{
          bubbleSizes: [12, 18],
          color: "#abcdef",
          name: "Operating cost",
          values: [4, 6],
          xValues: [10, 15],
        }],
      });

    expect(session.sheetObjects.setChartType(object.id, "column")).not.toBeNull();
    expect(session.sheetObjects.getReadModel().chartDataByObjectId[object.id]?.series)
      .toMatchObject([
        { name: "Revenue", values: [10, 15] },
        { color: "#abcdef", name: "Operating cost", values: [4, 6] },
        { name: "Plan", values: [12, 18] },
      ]);
  });

  it("keeps an inferred Bubble editable when every data row is hidden", () => {
    const { engine, object, session, sheetId } = createBubbleInferenceSession();

    expect(session.sheetObjects.updateChartDataOptions(object.id, {
      includeHiddenRows: false,
    })).not.toBeNull();
    expect(session.sheetObjects.setChartSeriesColor(object.id, 0, "#ea4335"))
      .not.toBeNull();
    expect(engine.hideRows(sheetId, 1, 3)).toBe(true);
    expect(session.sheetObjects.getChartEditorReadModel()).toMatchObject({
      series: [{
        bubbleSizeRangeText: "D2:D4",
        name: "Cost",
        valuesRangeText: "C2:C4",
        xValuesRangeText: "B2:B4",
      }],
      seriesCount: 1,
    });

    expect(session.sheetObjects.setChartSeriesColor(object.id, 0, "#abcdef"))
      .not.toBeNull();
    expect(engine.getSheetObject(object.id)?.chart?.series).toEqual([
      { sourceIndex: 0 },
      { color: "#abcdef", sourceIndex: 1 },
      { sourceIndex: 2 },
    ]);

    expect(engine.showRows(sheetId, 1, 3)).toBe(true);
    expect(engine.getResolvedChartData(object.id)?.series).toMatchObject([{
      bubbleSizes: [200, 400, 556],
      color: "#abcdef",
      name: "Cost",
      values: [167000, 267000, 229500],
      xValues: [200000, 300000, 262500],
    }]);
  });

  it("keeps an explicit source-index Bubble series editable when its Y column is hidden", () => {
    const { engine, object, session, sheetId } = createBubbleInferenceSession();

    expect(session.sheetObjects.setChartSeriesRange(object.id, 0, "xValues", {
      range: { start: { row: 1, col: 1 }, end: { row: 3, col: 1 } },
      sheetId,
    })).not.toBeNull();
    expect(session.sheetObjects.updateChartDataOptions(object.id, {
      includeHiddenColumns: false,
    })).not.toBeNull();
    expect(engine.hideColumns(sheetId, 2)).toBe(true);
    expect(engine.getResolvedChartData(object.id)?.series).toEqual([]);

    expect(session.sheetObjects.getChartEditorReadModel()).toMatchObject({
      series: [{
        bubbleSizeRangeText: "D2:D4",
        sourceIndex: 1,
        valuesRangeText: "C2:C4",
        xValuesRangeText: "B2:B4",
      }],
      seriesCount: 1,
    });
    expect(session.sheetObjects.setChartSeriesColor(object.id, 0, "#abcdef"))
      .not.toBeNull();
  });

  it("materializes an explicit Bubble size range while every data row is hidden", () => {
    const { engine, object, session, sheetId } = createBubbleInferenceSession();

    expect(engine.updateChartSpec(object.id, {
      series: [{
        sourceIndex: 1,
        xValuesSource: {
          range: { start: { row: 1, col: 1 }, end: { row: 3, col: 1 } },
          sheetId,
        },
      }],
    })).not.toBeNull();
    expect(session.sheetObjects.updateChartDataOptions(object.id, {
      includeHiddenRows: false,
    })).not.toBeNull();
    expect(engine.hideRows(sheetId, 1, 3)).toBe(true);
    expect(session.sheetObjects.getChartEditorReadModel()).toMatchObject({
      series: [{
        bubbleSizeRangeText: "",
        sourceIndex: 1,
        valuesRangeText: "C2:C4",
        xValuesRangeText: "B2:B4",
      }],
      seriesCount: 1,
    });

    expect(session.sheetObjects.setChartSeriesRange(object.id, 0, "bubbleSizes", {
      range: { start: { row: 1, col: 3 }, end: { row: 3, col: 3 } },
      sheetId,
    })).not.toBeNull();
    expect(engine.getSheetObject(object.id)?.chart?.series).toMatchObject([{
      bubbleSizeSource: {
        range: { start: { row: 1, col: 3 }, end: { row: 3, col: 3 } },
        sheetId,
      },
      sourceIndex: 1,
      xValuesSource: {
        range: { start: { row: 1, col: 1 }, end: { row: 3, col: 1 } },
        sheetId,
      },
    }]);
    expect(session.sheetObjects.getChartEditorReadModel()?.series[0])
      .toMatchObject({
        bubbleSizeRangeText: "D2:D4",
        valuesRangeText: "C2:C4",
      });
  });

  it("preserves the inferred series name when materializing its Y range", () => {
    const { engine, object, session, sheetId } = createBubbleInferenceSession();

    expect(session.sheetObjects.setChartSeriesRange(object.id, 0, "values", {
      range: { start: { row: 1, col: 2 }, end: { row: 3, col: 2 } },
      sheetId,
    })).not.toBeNull();
    expect(engine.getSheetObject(object.id)?.chart?.series).toMatchObject([{
      bubbleSizeSource: {
        range: { start: { row: 1, col: 3 }, end: { row: 3, col: 3 } },
      },
      nameSource: { cell: { row: 0, col: 2 }, sheetId },
      valuesSource: {
        range: { start: { row: 1, col: 2 }, end: { row: 3, col: 2 } },
      },
      xValuesSource: {
        range: { start: { row: 1, col: 1 }, end: { row: 3, col: 1 } },
      },
    }]);
    expect(engine.getResolvedChartData(object.id)?.series[0]?.name).toBe("Cost");
  });

  it("materializes full inferred Bubble ranges when an edge row is hidden", () => {
    const { engine, object, session, sheetId } = createBubbleInferenceSession();

    expect(session.sheetObjects.updateChartDataOptions(object.id, {
      includeHiddenRows: false,
    })).not.toBeNull();
    expect(engine.hideRows(sheetId, 3)).toBe(true);
    expect(session.sheetObjects.getChartEditorReadModel()?.series[0]).toMatchObject({
      bubbleSizeRangeText: "D2:D4",
      valuesRangeText: "C2:C4",
      xValuesRangeText: "B2:B4",
    });

    expect(session.sheetObjects.setChartSeriesRange(object.id, 0, "xValues", {
      range: { start: { row: 1, col: 1 }, end: { row: 3, col: 1 } },
      sheetId,
    })).not.toBeNull();
    expect(engine.getSheetObject(object.id)?.chart?.series).toMatchObject([{
      bubbleSizeSource: {
        range: { start: { row: 1, col: 3 }, end: { row: 3, col: 3 } },
      },
      sourceIndex: 1,
      xValuesSource: {
        range: { start: { row: 1, col: 1 }, end: { row: 3, col: 1 } },
      },
    }]);
    expect(session.sheetObjects.getReadModel().chartDataByObjectId[object.id]?.series[0])
      .toMatchObject({
        bubbleSizes: [200, 400],
        values: [167000, 267000],
        xValues: [200000, 300000],
      });

    expect(engine.showRows(sheetId, 3)).toBe(true);
    expect(session.sheetObjects.getReadModel().chartDataByObjectId[object.id]?.series[0])
      .toMatchObject({
        bubbleSizes: [200, 400, 556],
        values: [167000, 267000, 229500],
        xValues: [200000, 300000, 262500],
      });
  });

  it("keeps source-index Y aligned with an offset inferred Bubble X range", () => {
    const { engine, object, session, sheetId } = createBubbleInferenceSession();
    for (const [row, input] of [[5, "10"], [6, "20"], [7, "30"]] as const) {
      engine.setCellInput(sheetId, row, 4, input);
    }

    expect(session.sheetObjects.updateChartDataOptions(object.id, {
      includeHiddenRows: false,
    })).not.toBeNull();
    expect(session.sheetObjects.setChartSeriesRange(object.id, 0, "xValues", {
      range: { start: { row: 5, col: 4 }, end: { row: 7, col: 4 } },
      sheetId,
    })).not.toBeNull();

    expect(engine.hideRows(sheetId, 2)).toBe(true);
    expect(engine.getResolvedChartData(object.id)).toMatchObject({
      categories: ["BP", "Deel"],
      series: [{
        bubbleSizes: [200, 556],
        values: [167000, 229500],
        xValues: [10, 30],
      }],
    });

    expect(engine.showRows(sheetId, 2)).toBe(true);
    expect(engine.hideRows(sheetId, 6)).toBe(true);
    expect(engine.getResolvedChartData(object.id)).toMatchObject({
      categories: ["BP", "Deel"],
      series: [{
        bubbleSizes: [200, 556],
        values: [167000, 229500],
        xValues: [10, 30],
      }],
    });
  });

  it("materializes all inferred Bubble roles across a filtered middle-row gap", () => {
    const { engine, object, session, sheetId } = createBubbleInferenceSession();

    expect(engine.applyRangeFilter(
      sheetId,
      {
        topLeft: { row: 0, col: 0 },
        bottomRight: { row: 3, col: 3 },
      },
      { 0: { type: "oneOf", values: ["BP", "Deel"] } },
    )).toBe(true);
    expect(session.sheetObjects.updateChartDataOptions(object.id, {
      includeFilteredRows: false,
    })).not.toBeNull();
    expect(session.sheetObjects.getChartEditorReadModel()?.series[0]).toMatchObject({
      bubbleSizeRangeText: "D2:D4",
      valuesRangeText: "C2:C4",
      xValuesRangeText: "B2:B4",
    });

    expect(session.sheetObjects.setChartSeriesRange(object.id, 0, "values", {
      range: { start: { row: 1, col: 2 }, end: { row: 3, col: 2 } },
      sheetId,
    })).not.toBeNull();
    expect(engine.getSheetObject(object.id)?.chart?.series).toMatchObject([{
      bubbleSizeSource: {
        range: { start: { row: 1, col: 3 }, end: { row: 3, col: 3 } },
      },
      valuesSource: {
        range: { start: { row: 1, col: 2 }, end: { row: 3, col: 2 } },
      },
      xValuesSource: {
        range: { start: { row: 1, col: 1 }, end: { row: 3, col: 1 } },
      },
    }]);
    expect(session.sheetObjects.getReadModel().chartDataByObjectId[object.id]?.series[0])
      .toMatchObject({
        bubbleSizes: [200, 556],
        values: [167000, 229500],
        xValues: [200000, 262500],
      });

    expect(engine.clearRangeFilters(sheetId)).toBe(true);
    expect(session.sheetObjects.getReadModel().chartDataByObjectId[object.id]?.series[0])
      .toMatchObject({
        bubbleSizes: [200, 400, 556],
        values: [167000, 267000, 229500],
        xValues: [200000, 300000, 262500],
      });
  });
});
