import { describe, expect, it } from "vitest";
import {
  CIRCULAR_CHART_TYPES,
  createCircularCategoryScenario,
  createExplicitBubblePieScenario,
  createImplicitBubblePieScenario,
  createIndependentPointProjectionScenario,
  createSeriesIdentityScenario,
  REVERSIBLE_PIE_SOURCE_TYPES,
  SERIES_IDENTITY_CHART_TYPES,
} from "./helpers/chart-invariants";

describe("shared chart semantic invariants", () => {
  it.each(SERIES_IDENTITY_CHART_TYPES)(
    "%s retains durable series presentation through visibility and history",
    (type) => {
      const scenario = createSeriesIdentityScenario(type);
      const { engine, objectId, session, sheetId } = scenario;

      expect(engine.hideColumns(sheetId, 1)).toBe(true);
      expect(engine.getResolvedChartData(objectId)?.series).toMatchObject([{
        color: "#0000aa",
        name: "Visible",
        presentationIndex: 1,
        sourceIndex: 1,
        values: [100, 200, 300],
      }]);
      expect(scenario.render().series).toMatchObject([{
        color: "#0000aa",
        name: "Visible",
        style: { line: { color: "#0000bb", width: 4 } },
      }]);
      expect(session.sheetObjects.getChartEditorReadModel()?.series).toMatchObject([{
        color: "#0000aa",
        name: "Visible",
        style: { line: { color: "#0000bb", width: 4 } },
      }]);

      expect(session.sheetObjects.setChartSeriesColor(objectId, 0, "#123456"))
        .not.toBeNull();
      expect(engine.getSheetObject(objectId)?.chart?.series?.map((series) => series.color))
        .toEqual(["#aa0000", "#123456"]);
      expect(scenario.render().series[0]?.color).toBe("#123456");

      session.undo();
      expect(engine.getSheetObject(objectId)?.chart?.series?.map((series) => series.color))
        .toEqual(["#aa0000", "#0000aa"]);
      session.redo();
      expect(engine.getSheetObject(objectId)?.chart?.series?.map((series) => series.color))
        .toEqual(["#aa0000", "#123456"]);
    },
  );

  it.each(CIRCULAR_CHART_TYPES)(
    "%s retains logical category identity through hidden and filtered projections",
    (type) => {
      const scenario = createCircularCategoryScenario(type);
      const { engine, objectId, session, sheetId } = scenario;

      expect(engine.hideRows(sheetId, 2)).toBe(true);
      expect(engine.getResolvedChartData(objectId)).toMatchObject({
        categories: ["A", "C"],
        categoryIndexes: [0, 2],
      });
      expect(scenario.render().legendItems).toMatchObject([
        { categoryIndex: 0, color: "#aa0000", name: "A" },
        { categoryIndex: 2, color: "#0000aa", name: "C" },
      ]);
      expect(session.sheetObjects.getChartEditorReadModel()?.categoryItems).toEqual([
        { color: "#aa0000", index: 0, name: "A" },
        { color: "#0000aa", index: 2, name: "C" },
      ]);

      expect(session.sheetObjects.setChartCategoryColor(objectId, 2, "#123456"))
        .not.toBeNull();
      expect(engine.getSheetObject(objectId)?.chart?.categoryStyles?.[2])
        .toEqual({ color: "#123456" });
      session.undo();
      expect(engine.getSheetObject(objectId)?.chart?.categoryStyles?.[2])
        .toEqual({ color: "#0000aa" });
      session.redo();
      expect(engine.getSheetObject(objectId)?.chart?.categoryStyles?.[2])
        .toEqual({ color: "#123456" });

      expect(engine.showRows(sheetId, 2)).toBe(true);
      expect(engine.setFilteredRows(sheetId, [2])).toBe(true);
      expect(engine.getResolvedChartData(objectId)?.categoryIndexes).toEqual([0, 2]);
      expect(scenario.render().legendItems.map((item) => item.categoryIndex))
        .toEqual([0, 2]);
    },
  );

  it.each(REVERSIBLE_PIE_SOURCE_TYPES)(
    "%s survives a Pie round-trip without dropping dormant series",
    (type) => {
      const scenario = createSeriesIdentityScenario(type);
      const { engine, objectId, session, sheetId } = scenario;
      expect(engine.hideColumns(sheetId, 1)).toBe(true);

      expect(session.sheetObjects.setChartType(objectId, "pie")).not.toBeNull();
      expect(engine.getResolvedChartData(objectId)?.series.map((series) => series.name))
        .toEqual(["Visible"]);
      expect(engine.getSheetObject(objectId)?.chart?.series).toHaveLength(2);

      expect(engine.showColumns(sheetId, 1)).toBe(true);
      expect(session.sheetObjects.setChartType(objectId, type)).not.toBeNull();
      expect(engine.getResolvedChartData(objectId)?.series.map((series) => ({
        color: series.color,
        name: series.name,
      }))).toEqual([
        { color: "#0000aa", name: "Visible" },
        { color: "#aa0000", name: "Hidden" },
      ]);

      session.undo();
      expect(engine.getSheetObject(objectId)?.chart?.type).toBe("pie");
      expect(engine.getResolvedChartData(objectId)?.series.map((series) => series.name))
        .toEqual(["Visible"]);
      session.redo();
      expect(engine.getSheetObject(objectId)?.chart?.type).toBe(type);
      expect(engine.getResolvedChartData(objectId)?.series.map((series) => series.name))
        .toEqual(["Visible", "Hidden"]);
    },
  );

  it("keeps independently projected Bubble points attached to logical categories", () => {
    const scenario = createIndependentPointProjectionScenario();
    const { engine, objectId, sheetId } = scenario;
    expect(engine.hideRows(sheetId, 5)).toBe(true);

    expect(engine.getResolvedChartData(objectId)?.series).toMatchObject([{
      bubbleSizes: [100, 300],
      name: "Projected",
      values: [10, 30],
      xValues: [1, 3],
    }, {
      bubbleSizes: [1000, 1200, 1300],
      name: "Complete",
      values: [110, 120, 130],
      xValues: [11, 12, 13],
    }]);
    const model = scenario.render();
    if (model.kind !== "bubble") throw new Error("Expected Bubble render model");
    expect(model.bubbleSeries[0]?.points.map((point) => ({
      categoryIndex: point.categoryIndex,
      categoryName: point.categoryName,
      value: point.value,
      xValue: point.xValue,
    }))).toEqual([
      { categoryIndex: 0, categoryName: "A", value: 10, xValue: 1 },
      { categoryIndex: 2, categoryName: "C", value: 30, xValue: 3 },
    ]);
    expect(model.bubbleSeries[1]?.points.map((point) => point.categoryName))
      .toEqual(["A", "B", "C"]);
  });

  it("restores inferred Bubble roles and presentation after a Pie round-trip", () => {
    const scenario = createImplicitBubblePieScenario();
    const { engine, objectId, session, sheetId } = scenario;
    const semanticSeries = () => engine.getResolvedChartData(objectId)?.series.map((series) => ({
      bubbleSizes: series.bubbleSizes,
      color: series.color,
      name: series.name,
      pointIndexes: series.pointIndexes,
      presentationIndex: series.presentationIndex,
      sourceIndex: series.sourceIndex,
      values: series.values,
      xValues: series.xValues,
    }));
    const expectedBubbleSeries = [{
      bubbleSizes: [100, 200],
      color: "#123456",
      name: "Authored Y",
      pointIndexes: [0, 1],
      presentationIndex: 1,
      sourceIndex: 1,
      values: [10, 20],
      xValues: [1, 2],
    }];

    expect(semanticSeries()).toEqual(expectedBubbleSeries);
    const initialModel = scenario.render();
    if (initialModel.kind !== "bubble") throw new Error("Expected Bubble render model");
    expect(initialModel.bubbleSeries[0]).toMatchObject({
      color: "#123456",
      name: "Authored Y",
      style: {
        fill: { color: "#234567" },
        line: { color: "#345678", width: 3 },
        marker: { shape: "diamond", size: 9 },
      },
    });

    expect(session.sheetObjects.updateChartDataOptions(objectId, {
      includeHiddenRows: false,
    })).not.toBeNull();
    expect(engine.hideRows(sheetId, 1, 2)).toBe(true);
    expect(engine.getResolvedChartData(objectId)?.series).toEqual([]);

    expect(session.sheetObjects.setChartType(objectId, "pie")).not.toBeNull();
    expect(engine.getSheetObject(objectId)?.chart).toMatchObject({
      series: [
        {
          color: "#123456",
          name: "Authored Y",
          sourceIndex: 1,
          style: {
            fill: { color: "#234567" },
            line: { color: "#345678", width: 3 },
            marker: { shape: "diamond", size: 9 },
          },
        },
        { sourceIndex: 0 },
        { sourceIndex: 2 },
      ],
      type: "pie",
    });
    expect(engine.showRows(sheetId, 1, 2)).toBe(true);
    expect(engine.getResolvedChartData(objectId)?.series).toMatchObject([{
      color: "#123456",
      name: "Authored Y",
      sourceIndex: 1,
      values: [10, 20],
    }]);

    expect(session.sheetObjects.setChartType(objectId, "bubble")).not.toBeNull();
    expect(engine.getSheetObject(objectId)?.chart).toMatchObject({
      series: [
        { sourceIndex: 0 },
        { color: "#123456", sourceIndex: 1 },
        { sourceIndex: 2 },
      ],
      type: "bubble",
    });
    expect(semanticSeries()).toEqual(expectedBubbleSeries);
    const restoredModel = scenario.render();
    if (restoredModel.kind !== "bubble") throw new Error("Expected Bubble render model");
    expect(restoredModel.bubbleSeries[0]).toMatchObject({
      color: "#123456",
      name: "Authored Y",
      style: {
        fill: { color: "#234567" },
        line: { color: "#345678", width: 3 },
        marker: { shape: "diamond", size: 9 },
      },
    });

    session.undo();
    expect(engine.getSheetObject(objectId)?.chart?.type).toBe("pie");
    expect(engine.getResolvedChartData(objectId)?.series).toMatchObject([{
      color: "#123456",
      name: "Authored Y",
      sourceIndex: 1,
      values: [10, 20],
    }]);
    session.redo();
    expect(engine.getSheetObject(objectId)?.chart?.type).toBe("bubble");
    expect(semanticSeries()).toEqual(expectedBubbleSeries);
    const redoneModel = scenario.render();
    if (redoneModel.kind !== "bubble") throw new Error("Expected Bubble render model");
    expect(redoneModel.bubbleSeries[0]).toMatchObject({
      color: "#123456",
      name: "Authored Y",
      style: {
        fill: { color: "#234567" },
        line: { color: "#345678", width: 3 },
        marker: { shape: "diamond", size: 9 },
      },
    });
  });

  it("keeps explicit Bubble X/Y/size roles dormant through Pie", () => {
    const scenario = createExplicitBubblePieScenario();
    const { engine, objectId, session } = scenario;
    const initialChart = engine.getSheetObject(objectId)?.chart;
    const expectedRoles = {
      bubbleSizes: [100, 200],
      color: "#abcdef",
      name: "Explicit",
      values: [10, 20],
      xValues: [1, 2],
    };
    expect(engine.getResolvedChartData(objectId)?.series[0]).toMatchObject(expectedRoles);
    expect(engine.getSheetObject(objectId)?.chart?.source).toBeUndefined();

    expect(session.sheetObjects.setChartType(objectId, "pie")).not.toBeNull();
    expect(engine.getSheetObject(objectId)?.chart).toMatchObject({
      series: [{
        bubbleSizeSource: { range: { start: { row: 1, col: 2 }, end: { row: 2, col: 2 } } },
        color: "#abcdef",
        name: "Explicit",
        valuesSource: { range: { start: { row: 1, col: 1 }, end: { row: 2, col: 1 } } },
        xValuesSource: { range: { start: { row: 1, col: 0 }, end: { row: 2, col: 0 } } },
      }],
      type: "pie",
    });
    expect(engine.getSheetObject(objectId)?.chart?.series?.[0]?.sourceIndex)
      .toBeUndefined();
    expect(engine.getResolvedChartData(objectId)?.series[0]).toMatchObject({
      color: "#abcdef",
      name: "Explicit",
      values: [10, 20],
    });
    expect(engine.getResolvedChartData(objectId)?.categories).toEqual(["A", "B"]);

    expect(session.sheetObjects.setChartType(objectId, "bubble")).not.toBeNull();
    expect(engine.getSheetObject(objectId)?.chart).toEqual(initialChart);
    expect(engine.getSheetObject(objectId)?.chart?.source).toBeUndefined();
    expect(engine.getResolvedChartData(objectId)?.series[0]).toMatchObject(expectedRoles);
    session.undo();
    expect(engine.getSheetObject(objectId)?.chart?.type).toBe("pie");
    session.redo();
    expect(engine.getSheetObject(objectId)?.chart?.type).toBe("bubble");
    expect(engine.getSheetObject(objectId)?.chart).toEqual(initialChart);
    expect(engine.getSheetObject(objectId)?.chart?.source).toBeUndefined();
    expect(engine.getResolvedChartData(objectId)?.series[0]).toMatchObject(expectedRoles);
  });

  it("leaves a normal sourceful Pie semantic key unchanged when switching to Bubble", () => {
    const scenario = createSeriesIdentityScenario("line");
    const { engine, objectId, session } = scenario;
    const originalSource = engine.getSheetObject(objectId)?.chart?.source;
    const semanticKey = "msheet:source-less-bubble-pie:user-authored";
    expect(engine.updateChartSpec(objectId, {
      series: [
        { semanticKey, sourceIndex: 0 },
        { sourceIndex: 1 },
      ],
      type: "pie",
    })).not.toBeNull();

    expect(session.sheetObjects.setChartType(objectId, "bubble")).not.toBeNull();
    expect(engine.getSheetObject(objectId)?.chart).toMatchObject({
      series: [{ semanticKey, sourceIndex: 0 }, { sourceIndex: 1 }],
      source: originalSource,
      type: "bubble",
    });
    session.undo();
    expect(engine.getSheetObject(objectId)?.chart).toMatchObject({
      series: [{ semanticKey, sourceIndex: 0 }, { sourceIndex: 1 }],
      source: originalSource,
      type: "pie",
    });
    session.redo();
    expect(engine.getSheetObject(objectId)?.chart).toMatchObject({
      series: [{ semanticKey, sourceIndex: 0 }, { sourceIndex: 1 }],
      source: originalSource,
      type: "bubble",
    });
  });
});
