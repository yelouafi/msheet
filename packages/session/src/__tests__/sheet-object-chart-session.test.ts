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

  it("edits visible generic survivors by durable presentation identity", () => {
    const engine = new SpreadsheetEngine({ cols: 10, persistence: null, rows: 12 });
    const session = new SpreadsheetSession(engine);
    const sheetId = session.getState().activeSheetId;
    [
      ["Label", "First", "Area", "Scatter", "X", "New X"],
      ["A", "10", "100", "1000", "1", "11"],
      ["B", "20", "200", "2000", "2", "12"],
    ].forEach((row, rowIndex) => row.forEach((input, colIndex) => {
      engine.setCellInput(sheetId, rowIndex, colIndex, input);
    }));
    const xRange = (col: number) => ({
      range: { start: { row: 1, col }, end: { row: 2, col } },
      sheetId,
    });
    const firstStyle = { line: { color: "#111111", width: 2 } };
    const areaStyle = { fill: { color: "#222222" } };
    const scatterStyle = { marker: { shape: "diamond" as const, size: 8 } };
    const object = engine.createChartSheetObject(sheetId, {
      anchor: { cell: { row: 0, col: 7 } },
      chart: {
        dataOptions: { includeHiddenColumns: false },
        series: [{
          name: "First",
          sourceIndex: 0,
          style: firstStyle,
        }, {
          axisGroup: "secondary",
          chartType: "area",
          name: "Area",
          sourceIndex: 1,
          style: areaStyle,
        }, {
          axisGroup: "secondary",
          chartType: "scatter",
          name: "Scatter",
          sourceIndex: 2,
          style: scatterStyle,
          xValuesSource: xRange(4),
        }],
        source: {
          kind: "range",
          orientation: "columns",
          range: { start: { row: 0, col: 0 }, end: { row: 2, col: 3 } },
          sheetId,
        },
        type: "line",
      },
    });
    if (!object) throw new Error("Expected chart object");
    expect(session.sheetObjects.selectObject(object.id)).toBe(true);
    expect(engine.hideColumns(sheetId, 1)).toBe(true);

    expect(engine.getResolvedChartData(object.id)?.series).toMatchObject([
      { name: "Area", presentationIndex: 1, sourceIndex: 1 },
      { name: "Scatter", presentationIndex: 2, sourceIndex: 2 },
    ]);
    expect(session.sheetObjects.getChartEditorReadModel()?.series).toMatchObject([{
      axisGroup: "secondary",
      chartTypeOverride: "area",
      name: "Area",
      style: areaStyle,
      valuesRangeText: "C2:C3",
    }, {
      axisGroup: "secondary",
      chartTypeOverride: "scatter",
      name: "Scatter",
      style: scatterStyle,
      valuesRangeText: "D2:D3",
      xValuesRangeText: "E2:E3",
    }]);

    expect(session.sheetObjects.setChartSeriesAxisGroup(object.id, 0, "primary"))
      .not.toBeNull();
    expect(session.sheetObjects.setChartSeriesType(object.id, 0, "line"))
      .not.toBeNull();
    expect(session.sheetObjects.setChartSeriesName(object.id, 0, {
      kind: "text",
      text: "Updated area",
    })).not.toBeNull();
    expect(session.sheetObjects.setChartSeriesRange(object.id, 1, "xValues", xRange(5)))
      .not.toBeNull();
    const updatedScatterStyle = {
      marker: { shape: "square" as const, size: 10 },
    };
    expect(session.sheetObjects.setChartSeriesStyle(object.id, 1, updatedScatterStyle))
      .not.toBeNull();

    expect(engine.getSheetObject(object.id)?.chart?.series).toMatchObject([{
      name: "First",
      sourceIndex: 0,
      style: firstStyle,
    }, {
      chartType: "line",
      name: "Updated area",
      sourceIndex: 1,
    }, {
      axisGroup: "secondary",
      chartType: "scatter",
      name: "Scatter",
      sourceIndex: 2,
      style: updatedScatterStyle,
      xValuesSource: xRange(5),
    }]);
    session.undo();
    expect(engine.getSheetObject(object.id)?.chart?.series?.[2]?.style)
      .toEqual(scatterStyle);
    session.redo();
    expect(engine.getSheetObject(object.id)?.chart?.series?.[2]?.style)
      .toEqual(updatedScatterStyle);
  });

  it("converts the first visible durable series to Pie with undo and redo", () => {
    const engine = new SpreadsheetEngine({ cols: 8, persistence: null, rows: 8 });
    const session = new SpreadsheetSession(engine);
    const sheetId = session.getState().activeSheetId;
    [
      ["Category", "Hidden", "Visible"],
      ["A", "10", "100"],
      ["B", "20", "200"],
    ].forEach((row, rowIndex) => row.forEach((input, colIndex) => {
      engine.setCellInput(sheetId, rowIndex, colIndex, input);
    }));
    const object = engine.createChartSheetObject(sheetId, {
      anchor: { cell: { row: 0, col: 5 } },
      chart: {
        dataOptions: { includeHiddenColumns: false },
        series: [
          { name: "Hidden", sourceIndex: 0, style: { fill: { color: "#aa0000" } } },
          { name: "Visible", sourceIndex: 1, style: { fill: { color: "#0000aa" } } },
        ],
        source: {
          kind: "range",
          orientation: "columns",
          range: { start: { row: 0, col: 0 }, end: { row: 2, col: 2 } },
          sheetId,
        },
        type: "line",
      },
    });
    if (!object) throw new Error("Expected chart object");
    expect(engine.hideColumns(sheetId, 1)).toBe(true);
    expect(engine.getResolvedChartData(object.id)?.series.map((series) => series.name))
      .toEqual(["Visible"]);

    expect(session.sheetObjects.setChartType(object.id, "pie")).not.toBeNull();
    expect(engine.getSheetObject(object.id)?.chart).toMatchObject({
      series: [
        { name: "Visible", sourceIndex: 1, style: { fill: { color: "#0000aa" } } },
        { name: "Hidden", sourceIndex: 0, style: { fill: { color: "#aa0000" } } },
      ],
      type: "pie",
    });
    expect(engine.getResolvedChartData(object.id)?.series.map((series) => series.name))
      .toEqual(["Visible"]);

    session.undo();
    expect(engine.getSheetObject(object.id)?.chart).toMatchObject({
      series: [
        { name: "Hidden", sourceIndex: 0, style: { fill: { color: "#aa0000" } } },
        { name: "Visible", sourceIndex: 1, style: { fill: { color: "#0000aa" } } },
      ],
      type: "line",
    });
    session.redo();
    expect(engine.getSheetObject(object.id)?.chart).toMatchObject({
      series: [
        { name: "Visible", sourceIndex: 1 },
        { name: "Hidden", sourceIndex: 0 },
      ],
      type: "pie",
    });
    expect(engine.showColumns(sheetId, 1)).toBe(true);
    expect(engine.getResolvedChartData(object.id)?.series.map((series) => series.name))
      .toEqual(["Visible"]);

    expect(session.sheetObjects.setChartType(object.id, "scatter")).not.toBeNull();
    expect(engine.getResolvedChartData(object.id)?.series.map((series) => series.name))
      .toEqual(["Visible", "Hidden"]);
    session.undo();
    expect(engine.getSheetObject(object.id)?.chart?.type).toBe("pie");
    expect(engine.getResolvedChartData(object.id)?.series.map((series) => series.name))
      .toEqual(["Visible"]);
    session.redo();
    expect(engine.getSheetObject(object.id)?.chart?.type).toBe("scatter");
    expect(engine.getResolvedChartData(object.id)?.series.map((series) => series.name))
      .toEqual(["Visible", "Hidden"]);
  });

  it("materializes the first visible implicit series when converting to Pie", () => {
    const engine = new SpreadsheetEngine({ cols: 8, persistence: null, rows: 8 });
    const session = new SpreadsheetSession(engine);
    const sheetId = session.getState().activeSheetId;
    [
      ["Category", "Hidden", "Visible"],
      ["A", "10", "100"],
      ["B", "20", "200"],
    ].forEach((row, rowIndex) => row.forEach((input, colIndex) => {
      engine.setCellInput(sheetId, rowIndex, colIndex, input);
    }));
    const object = engine.createChartSheetObject(sheetId, {
      anchor: { cell: { row: 0, col: 5 } },
      chart: {
        dataOptions: { includeHiddenColumns: false },
        source: {
          kind: "range",
          orientation: "columns",
          range: { start: { row: 0, col: 0 }, end: { row: 2, col: 2 } },
          sheetId,
        },
        type: "line",
      },
    });
    if (!object) throw new Error("Expected chart object");
    expect(engine.hideColumns(sheetId, 1)).toBe(true);
    expect(engine.getResolvedChartData(object.id)?.series.map((series) => series.name))
      .toEqual(["Visible"]);

    expect(session.sheetObjects.setChartType(object.id, "pie")).not.toBeNull();
    expect(engine.getSheetObject(object.id)?.chart).toMatchObject({
      series: [{ sourceIndex: 1 }, { sourceIndex: 0 }],
      type: "pie",
    });
    expect(engine.showColumns(sheetId, 1)).toBe(true);
    expect(engine.getResolvedChartData(object.id)?.series.map((series) => series.name))
      .toEqual(["Visible"]);

    expect(engine.hideColumns(sheetId, 1)).toBe(true);
    session.undo();
    expect(engine.getSheetObject(object.id)?.chart).toMatchObject({ type: "line" });
    expect(engine.getSheetObject(object.id)?.chart?.series).toBeUndefined();
    expect(engine.showColumns(sheetId, 1)).toBe(true);
    expect(engine.getResolvedChartData(object.id)?.series.map((series) => series.name))
      .toEqual(["Hidden", "Visible"]);

    session.redo();
    expect(engine.getSheetObject(object.id)?.chart).toMatchObject({
      series: [{ sourceIndex: 1 }, { sourceIndex: 0 }],
      type: "pie",
    });
  });

  it("edits projected circular categories by durable logical identity with history", () => {
    const engine = new SpreadsheetEngine({ cols: 8, persistence: null, rows: 12 });
    const session = new SpreadsheetSession(engine);
    const sheetId = session.getState().activeSheetId;
    [
      ["Category", "Sales"],
      ["A", "10"],
      ["B", "20"],
      ["C", "30"],
    ].forEach((row, rowIndex) => row.forEach((input, colIndex) => {
      engine.setCellInput(sheetId, rowIndex, colIndex, input);
    }));
    session.selection.setRange({ row: 0, col: 0 }, { row: 3, col: 1 });
    const object = session.sheetObjects.createChartFromSelection();
    if (!object) throw new Error("Expected chart object");
    expect(session.sheetObjects.setChartType(object.id, "pie")).not.toBeNull();
    expect(session.sheetObjects.updateChartDataOptions(object.id, {
      includeFilteredRows: false,
      includeHiddenRows: false,
    })).not.toBeNull();
    expect(session.sheetObjects.setChartCategoryColor(object.id, 0, "#aa0000"))
      .not.toBeNull();
    expect(session.sheetObjects.setChartCategoryColor(object.id, 1, "#00aa00"))
      .not.toBeNull();
    expect(session.sheetObjects.setChartCategoryColor(object.id, 2, "#0000aa"))
      .not.toBeNull();

    expect(engine.hideRows(sheetId, 2)).toBe(true);
    expect(session.sheetObjects.getChartEditorReadModel()?.categoryItems).toEqual([
      { color: "#aa0000", index: 0, name: "A" },
      { color: "#0000aa", index: 2, name: "C" },
    ]);
    expect(session.sheetObjects.setChartCategoryColor(object.id, 2, "#123456"))
      .not.toBeNull();
    expect(engine.getSheetObject(object.id)?.chart?.categoryStyles).toEqual([
      { color: "#aa0000" },
      { color: "#00aa00" },
      { color: "#123456" },
    ]);
    session.undo();
    expect(engine.getSheetObject(object.id)?.chart?.categoryStyles?.[2])
      .toEqual({ color: "#0000aa" });
    session.redo();
    expect(engine.getSheetObject(object.id)?.chart?.categoryStyles?.[2])
      .toEqual({ color: "#123456" });

    expect(engine.showRows(sheetId, 2)).toBe(true);
    expect(engine.setFilteredRows(sheetId, [2])).toBe(true);
    expect(session.sheetObjects.getChartEditorReadModel()?.categoryItems).toEqual([
      { color: "#aa0000", index: 0, name: "A" },
      { color: "#123456", index: 2, name: "C" },
    ]);
  });

  it("enforces Pie as single-series while Doughnut remains multi-series", () => {
    const { engine, object, session, sheetId } = createChartSession();
    expect(session.sheetObjects.setChartType(object.id, "pie")).not.toBeNull();
    expect(session.sheetObjects.getChartEditorReadModel()?.series).toHaveLength(1);
    expect(session.sheetObjects.addChartSeries(object.id, {
      range: { start: { row: 1, col: 3 }, end: { row: 2, col: 3 } },
      sheetId,
    })).toBeNull();

    expect(session.sheetObjects.setChartType(object.id, "doughnut")).not.toBeNull();
    expect(session.sheetObjects.addChartSeries(object.id, {
      range: { start: { row: 1, col: 3 }, end: { row: 2, col: 3 } },
      sheetId,
    }, { name: "Plan" })).not.toBeNull();
    expect(engine.getResolvedChartData(object.id)?.series.length).toBeGreaterThan(1);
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
        categories: [{text: "1"}, {text: "10"}, {text: "1000"}],
        series: [{name: "Y", points: [{"y": {"numericValue": 2}}, {"y": {"numericValue": 5}}, {"y": {"numericValue": 8}}]}],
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
      .toMatchObject({points: [{"y": {"numericValue": 10}, "x": {"numericValue": 4}, "bubbleSize": {"numericValue": 12}}, {"y": {"numericValue": 15}, "x": {"numericValue": 6}, "bubbleSize": {"numericValue": 18}}]});
  });

  it("preserves an exact cross-sheet source name when explicit Y is cleared", () => {
    const engine = new SpreadsheetEngine({ cols: 8, persistence: null, rows: 12 });
    const session = new SpreadsheetSession(engine);
    const sourceSheetId = session.getState().activeSheetId;
    const roleSheetId = engine.addSheet();
    for (const [row, col, input] of [
      [0, 0, "Label"], [0, 1, "X"], [0, 2, "Metadata Y"], [0, 3, "Size"],
      [1, 0, "A"], [1, 1, "1"], [1, 2, "10"], [1, 3, "100"],
      [2, 0, "B"], [2, 1, "2"], [2, 2, "20"], [2, 3, "200"],
    ] as const) engine.setCellInput(sourceSheetId, row, col, input);
    for (const [row, col, input] of [
      [0, 0, "3"], [1, 0, "4"],
      [0, 1, "30"], [1, 1, "40"],
      [0, 2, "300"], [1, 2, "400"],
    ] as const) engine.setCellInput(roleSheetId, row, col, input);
    const xValuesSource = {
      range: { start: { row: 0, col: 0 }, end: { row: 1, col: 0 } },
      sheetId: roleSheetId,
    };
    const valuesSource = {
      range: { start: { row: 0, col: 1 }, end: { row: 1, col: 1 } },
      sheetId: roleSheetId,
    };
    const bubbleSizeSource = {
      range: { start: { row: 0, col: 2 }, end: { row: 1, col: 2 } },
      sheetId: roleSheetId,
    };
    const object = engine.createChartSheetObject(sourceSheetId, {
      anchor: { cell: { row: 0, col: 5 } },
      chart: {
        series: [{
          bubbleSizeSource,
          sourceIndex: 1,
          valuesSource,
          xValuesSource,
        }],
        source: {
          kind: "range",
          orientation: "columns",
          range: { start: { row: 0, col: 0 }, end: { row: 2, col: 3 } },
          sheetId: sourceSheetId,
        },
        type: "bubble",
      },
    });
    if (!object) throw new Error("Expected chart object");
    expect(session.sheetObjects.selectObject(object.id)).toBe(true);

    expect(session.sheetObjects.getChartEditorReadModel()?.series[0]).toMatchObject({
      name: "Metadata Y",
      nameRangeText: "C1",
      nameSheetId: sourceSheetId,
      valuesRangeText: "B1:B2",
      valuesSheetId: roleSheetId,
    });
    expect(session.sheetObjects.setChartSeriesRange(object.id, 0, "values", undefined))
      .not.toBeNull();
    expect(engine.getSheetObject(object.id)?.chart?.series?.[0]).toMatchObject({
      bubbleSizeSource,
      nameSource: { cell: { row: 0, col: 2 }, sheetId: sourceSheetId },
      xValuesSource,
    });
    expect(engine.getSheetObject(object.id)?.chart?.series?.[0]?.sourceIndex)
      .toBeUndefined();
    expect(engine.getSheetObject(object.id)?.chart?.series?.[0]?.valuesSource)
      .toBeUndefined();
    expect(session.sheetObjects.getChartEditorReadModel()?.series[0]).toMatchObject({
      name: "Metadata Y",
      nameRangeText: "C1",
      nameSheetId: sourceSheetId,
      valuesRangeText: "",
    });
    session.undo();
    expect(engine.getSheetObject(object.id)?.chart?.series?.[0]).toMatchObject({
      sourceIndex: 1,
      valuesSource,
    });
    session.redo();
    expect(session.sheetObjects.getChartEditorReadModel()?.series[0]?.name)
      .toBe("Metadata Y");
  });

  it("keeps spec-indexed legacy Bubble styles when metadata indexes are duplicated", () => {
    const engine = new SpreadsheetEngine({ cols: 8, persistence: null, rows: 12 });
    const session = new SpreadsheetSession(engine);
    const sourceSheetId = session.getState().activeSheetId;
    const firstRoleSheetId = engine.addSheet();
    const secondRoleSheetId = engine.addSheet();
    for (const [row, col, input] of [
      [0, 0, "Label"], [0, 1, "X"], [0, 2, "Y"], [0, 3, "Size"],
      [1, 0, "A"], [1, 1, "1"], [1, 2, "10"], [1, 3, "100"],
      [2, 0, "B"], [2, 1, "2"], [2, 2, "20"], [2, 3, "200"],
    ] as const) engine.setCellInput(sourceSheetId, row, col, input);
    for (const sheetId of [firstRoleSheetId, secondRoleSheetId]) {
      for (const [row, col, input] of [
        [0, 0, "1"], [1, 0, "2"],
        [0, 1, "10"], [1, 1, "20"],
        [0, 2, "100"], [1, 2, "200"],
      ] as const) engine.setCellInput(sheetId, row, col, input);
    }
    const roleSeries = (sheetId: string) => ({
      bubbleSizeSource: {
        range: { start: { row: 0, col: 2 }, end: { row: 1, col: 2 } },
        sheetId,
      },
      sourceIndex: 1,
      valuesSource: {
        range: { start: { row: 0, col: 1 }, end: { row: 1, col: 1 } },
        sheetId,
      },
      xValuesSource: {
        range: { start: { row: 0, col: 0 }, end: { row: 1, col: 0 } },
        sheetId,
      },
    });
    const firstStyle = {
      fill: { color: "#111111" },
      line: { color: "#222222", width: 2 },
      marker: { shape: "square" as const, size: 6 },
    };
    const secondStyle = {
      fill: { color: "#333333" },
      line: { color: "#444444", width: 4 },
      marker: { shape: "diamond" as const, size: 10 },
    };
    const object = engine.createChartSheetObject(sourceSheetId, {
      anchor: { cell: { row: 0, col: 5 } },
      chart: {
        dataOptions: { includeHiddenRows: false },
        series: [roleSeries(firstRoleSheetId), roleSeries(secondRoleSheetId)],
        seriesStyles: [firstStyle, secondStyle],
        source: {
          kind: "range",
          orientation: "columns",
          range: { start: { row: 0, col: 0 }, end: { row: 2, col: 3 } },
          sheetId: sourceSheetId,
        },
        type: "bubble",
      },
    });
    if (!object) throw new Error("Expected chart object");
    expect(session.sheetObjects.selectObject(object.id)).toBe(true);
    expect(engine.hideRows(firstRoleSheetId, 0, 2)).toBe(true);

    expect(session.sheetObjects.getReadModel().chartDataByObjectId[object.id]?.series)
      .toMatchObject([{ presentationIndex: 1, sourceIndex: 1 }]);
    expect(session.sheetObjects.getChartEditorReadModel()?.series.map((series) => series.style))
      .toEqual([firstStyle, secondStyle]);
    expect(session.sheetObjects.setChartSeriesRange(
      object.id,
      1,
      "xValues",
      roleSeries(secondRoleSheetId).xValuesSource,
    )).not.toBeNull();
    expect(engine.getSheetObject(object.id)?.chart?.seriesStyles).toBeUndefined();
    expect(engine.getSheetObject(object.id)?.chart?.series?.map((series) => series.style))
      .toEqual([firstStyle, secondStyle]);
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
    const ySource = {
      range: { start: { row: 0, col: 1 }, end: { row: 2, col: 1 } },
      sheetId: dataSheetId,
    };
    const object = engine.createChartSheetObject(chartSheetId, {
      anchor: { cell: { row: 0, col: 4 } },
      chart: {
        series: [{
          bubbleSizeSource: sizeSource,
          name: "Cross-sheet",
          valuesSource: ySource,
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

    expect(session.sheetObjects.setChartSeriesRange(
      object.id,
      0,
      "values",
      undefined,
    )).not.toBeNull();
    expect(session.sheetObjects.getChartEditorReadModel()).toMatchObject({
      series: [{
        bubbleSizeRangeText: "C1:C3",
        name: "Cross-sheet",
        valuesRangeText: "",
        xValuesRangeText: "A1:A3",
      }],
      seriesCount: 1,
    });
    session.undo();
    expect(session.sheetObjects.getChartEditorReadModel()?.series[0]?.valuesRangeText)
      .toBe("B1:B3");
    session.redo();
    expect(session.sheetObjects.getChartEditorReadModel()?.series[0]?.valuesRangeText)
      .toBe("");
    expect(session.sheetObjects.setChartSeriesRange(
      object.id,
      0,
      "values",
      ySource,
    )).not.toBeNull();
    expect(engine.getResolvedChartData(object.id)?.series).toMatchObject([{
      bubbleSizes: [100, 200, 300],
      values: [10, 20, 30],
      xValues: [1, 2, 3],
    }]);
  });

  it("edits complete explicit Bubble roles while its global source is hidden", () => {
    const engine = new SpreadsheetEngine({
      cols: 8,
      persistence: null,
      rows: 12,
    });
    const session = new SpreadsheetSession(engine);
    const chartSheetId = session.getState().activeSheetId;
    const roleSheetId = engine.addSheet();
    for (const [row, label, legacy] of [
      [0, "Label", "Legacy"],
      [1, "A", "7"],
      [2, "B", "8"],
    ] as const) {
      engine.setCellInput(chartSheetId, row, 0, label);
      engine.setCellInput(chartSheetId, row, 1, legacy);
    }
    for (const [row, x, y, size] of [
      [0, "1", "10", "100"],
      [1, "2", "20", "200"],
      [2, "3", "30", "300"],
    ] as const) {
      engine.setCellInput(roleSheetId, row, 0, x);
      engine.setCellInput(roleSheetId, row, 1, y);
      engine.setCellInput(roleSheetId, row, 2, size);
    }
    const object = engine.createChartSheetObject(chartSheetId, {
      anchor: { cell: { row: 0, col: 4 } },
      chart: {
        dataOptions: { includeHiddenColumns: false },
        series: [{
          bubbleSizeSource: {
            range: { start: { row: 0, col: 2 }, end: { row: 2, col: 2 } },
            sheetId: roleSheetId,
          },
          name: "Explicit",
          valuesSource: {
            range: { start: { row: 0, col: 1 }, end: { row: 2, col: 1 } },
            sheetId: roleSheetId,
          },
          xValuesSource: {
            range: { start: { row: 0, col: 0 }, end: { row: 2, col: 0 } },
            sheetId: roleSheetId,
          },
        }],
        source: {
          kind: "range",
          orientation: "columns",
          range: { start: { row: 0, col: 0 }, end: { row: 2, col: 1 } },
          sheetId: chartSheetId,
        },
        type: "bubble",
      },
    });
    if (!object) throw new Error("Expected chart object");
    expect(session.sheetObjects.selectObject(object.id)).toBe(true);
    expect(engine.hideColumns(chartSheetId, 0, 2)).toBe(true);

    expect(session.sheetObjects.getChartEditorReadModel()).toMatchObject({
      series: [{
        bubbleSizeRangeText: "C1:C3",
        bubbleSizeSheetId: roleSheetId,
        name: "Explicit",
        valuesRangeText: "B1:B3",
        valuesSheetId: roleSheetId,
        xValuesRangeText: "A1:A3",
        xValuesSheetId: roleSheetId,
      }],
      seriesCount: 1,
    });
    expect(session.sheetObjects.setChartSeriesColor(object.id, 0, "#123456"))
      .not.toBeNull();
    expect(engine.getResolvedChartData(object.id)?.series[0]).toMatchObject({
      bubbleSizes: [100, 200, 300],
      color: "#123456",
      values: [10, 20, 30],
      xValues: [1, 2, 3],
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
        categories: [{text: "Jan"}, {text: "Feb"}],
        series: [{name: "Cost", points: [{"y": {"numericValue": 4}, "x": {"numericValue": 10}, "bubbleSize": {"numericValue": 12}}, {"y": {"numericValue": 6}, "x": {"numericValue": 15}, "bubbleSize": {"numericValue": 18}}]}],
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
        categories: [{text: "Jan"}, {text: "Feb"}, {text: "Mar"}],
        series: [{name: "Cost", points: [{"y": {"numericValue": 4}, "x": {"numericValue": 10}, "bubbleSize": {"numericValue": 12}}, {"y": {"numericValue": 6}, "x": {"numericValue": 15}, "bubbleSize": {"numericValue": 18}}, {"y": {"numericValue": 8}, "x": {"numericValue": 20}, "bubbleSize": {"numericValue": 24}}]}],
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
      nameSource: { cell: { row: 2, col: 0 }, sheetId },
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
        series: [{color: "#123456",
          name: "Cost", points: [{"y": {"numericValue": 4}, "x": {"numericValue": 10}, "bubbleSize": {"numericValue": 12}}, {"y": {"numericValue": 6}, "x": {"numericValue": 15}, "bubbleSize": {"numericValue": 18}}]}],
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
      .toBe("#34a853");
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
        series: [{color: "#abcdef",
          name: "Operating cost", points: [{"y": {"numericValue": 4}, "x": {"numericValue": 10}, "bubbleSize": {"numericValue": 12}}, {"y": {"numericValue": 6}, "x": {"numericValue": 15}, "bubbleSize": {"numericValue": 18}}]}],
      });

    expect(session.sheetObjects.setChartType(object.id, "column")).not.toBeNull();
    expect(session.sheetObjects.getReadModel().chartDataByObjectId[object.id]?.series)
      .toMatchObject([
        {name: "Revenue", points: [{"y": {"numericValue": 10}}, {"y": {"numericValue": 15}}]},
        {color: "#abcdef", name: "Operating cost", points: [{"y": {"numericValue": 4}}, {"y": {"numericValue": 6}}]},
        {name: "Plan", points: [{"y": {"numericValue": 12}}, {"y": {"numericValue": 18}}]},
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
      .toMatchObject({points: [{"y": {"numericValue": 167000}, "x": {"numericValue": 200000}, "bubbleSize": {"numericValue": 200}}, {"y": {"numericValue": 267000}, "x": {"numericValue": 300000}, "bubbleSize": {"numericValue": 400}}]});

    expect(engine.showRows(sheetId, 3)).toBe(true);
    expect(session.sheetObjects.getReadModel().chartDataByObjectId[object.id]?.series[0])
      .toMatchObject({points: [{"y": {"numericValue": 167000}, "x": {"numericValue": 200000}, "bubbleSize": {"numericValue": 200}}, {"y": {"numericValue": 267000}, "x": {"numericValue": 300000}, "bubbleSize": {"numericValue": 400}}, {"y": {"numericValue": 229500}, "x": {"numericValue": 262500}, "bubbleSize": {"numericValue": 556}}]});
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
      .toMatchObject({points: [{"y": {"numericValue": 167000}, "x": {"numericValue": 200000}, "bubbleSize": {"numericValue": 200}}, {"y": {"numericValue": 229500}, "x": {"numericValue": 262500}, "bubbleSize": {"numericValue": 556}}]});

    expect(engine.clearRangeFilters(sheetId)).toBe(true);
    expect(session.sheetObjects.getReadModel().chartDataByObjectId[object.id]?.series[0])
      .toMatchObject({points: [{"y": {"numericValue": 167000}, "x": {"numericValue": 200000}, "bubbleSize": {"numericValue": 200}}, {"y": {"numericValue": 267000}, "x": {"numericValue": 300000}, "bubbleSize": {"numericValue": 400}}, {"y": {"numericValue": 229500}, "x": {"numericValue": 262500}, "bubbleSize": {"numericValue": 556}}]});
  });
});
