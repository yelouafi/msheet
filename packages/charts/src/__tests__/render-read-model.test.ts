import { describe, expect, it } from "vitest";
import type { ChartSheetObjectSpec, ResolvedChartData } from "@msheet/core/types";
import {
  SUPPORTED_CHART_RENDER_TYPES,
  createChartRenderViewModel,
  getChartSeriesColor,
  isSupportedChartRenderType,
} from "../render-read-model";

const source: ResolvedChartData["source"] = {
  kind: "range",
  sheetId: "sheet-1",
  range: {
    start: { row: 0, col: 0 },
    end: { row: 2, col: 2 },
  },
  orientation: "columns",
};

describe("chart render read model", () => {
  it("derives column groups, legend items, colors, and value axis from resolved data", () => {
    const model = createChartRenderViewModel({
      chart: { showLegend: true, title: "Revenue" },
      data: {
        categories: ["Jan", "Feb"],
        series: [
          { name: "Sales", values: [10, 20] },
          { name: "Cost", values: [4, null] },
        ],
        source,
      },
      fallbackTitle: "Chart 1",
    });

    expect(model).toMatchObject({
      chartType: "column",
      kind: "column",
      legend: {
        overlay: false,
        position: "right",
      },
      showLegend: true,
      status: "ready",
      title: "Revenue",
      valueAxis: {
        baseline: 0,
        baselineRatio: 0,
        baselineXRatio: 0,
        baselineYRatio: 1,
        max: 20,
        min: 0,
        positiveSpan: 20,
        span: 20,
        ticks: [
          { isBaseline: true, label: "0", ratio: 0, value: 0, xRatio: 0, yRatio: 1 },
          { isBaseline: false, label: "5", ratio: 0.25, value: 5, xRatio: 0.25, yRatio: 0.75 },
          { isBaseline: false, label: "10", ratio: 0.5, value: 10, xRatio: 0.5, yRatio: 0.5 },
          { isBaseline: false, label: "15", ratio: 0.75, value: 15, xRatio: 0.75, yRatio: 0.25 },
          { isBaseline: false, label: "20", ratio: 1, value: 20, xRatio: 1, yRatio: 0 },
        ],
      },
    });
    expect(model.legendItems).toEqual([
      { color: "#4285f4", name: "Sales", seriesIndex: 0 },
      { color: "#34a853", name: "Cost", seriesIndex: 1 },
    ]);
    if (model.kind !== "column") {
      throw new Error("Expected column chart render model");
    }
    expect(model.columnGroups[1]).toMatchObject({
      bars: [
        {
          axisGroup: "primary",
          categoryIndex: 1,
          categoryName: "Feb",
          color: "#4285f4",
          columnLeftRatio: 0.5862,
          columnWidthRatio: 0.1476,
          dataLabelText: "20",
          direction: "positive",
          heightRatio: 1,
          leftRatio: 0,
          seriesIndex: 0,
          seriesName: "Sales",
          topRatio: 0,
          value: 20,
          valueLabel: "20",
          valueRatio: 1,
          widthRatio: 1,
        },
        {
          axisGroup: "primary",
          categoryIndex: 1,
          categoryName: "Feb",
          color: "#34a853",
          columnLeftRatio: 0.7662,
          columnWidthRatio: 0.1476,
          dataLabelText: "",
          direction: "blank",
          heightRatio: 0,
          leftRatio: 0,
          seriesIndex: 1,
          seriesName: "Cost",
          topRatio: 1,
          value: null,
          valueLabel: "",
          valueRatio: 0,
          widthRatio: 0,
        },
      ],
      categoryIndex: 1,
      name: "Feb",
    });
  });

  it("derives positioned and overlay legend layout for single-series charts", () => {
    const model = createChartRenderViewModel({
      chart: {
        legend: {
          overlay: true,
          position: "topRight",
        },
        showLegend: true,
        type: "line",
      },
      data: {
        categories: ["Jan", "Feb"],
        series: [{
          name: "A single unusually long series name",
          values: [10, 20],
        }],
        source,
      },
      fallbackTitle: "Chart 1",
    });

    expect(model).toMatchObject({
      legend: {
        overlay: true,
        position: "topRight",
      },
      legendItems: [{
        color: "#4285f4",
        name: "A single unusually long series name",
        seriesIndex: 0,
      }],
      showLegend: true,
    });
  });

  it("expands the value axis to nice round tick steps", () => {
    const model = createChartRenderViewModel({
      chart: {},
      data: {
        categories: ["Jan", "Feb"],
        series: [{ name: "Sales", values: [10, 24] }],
        source,
      },
      fallbackTitle: "Chart 1",
    });

    expect(model.valueAxis).toMatchObject({ max: 25, min: 0, span: 25 });
    expect(model.valueAxis.ticks.map((tick) => tick.value)).toEqual([0, 5, 10, 15, 20, 25]);
    expect(model.valueAxis.ticks.map((tick) => tick.label)).toEqual(["0", "5", "10", "15", "20", "25"]);

    const mixed = createChartRenderViewModel({
      chart: {},
      data: {
        categories: ["Jan", "Feb"],
        series: [{ name: "Profit", values: [-7, 33] }],
        source,
      },
      fallbackTitle: "Chart 1",
    });
    expect(mixed.valueAxis).toMatchObject({ max: 40, min: -10, span: 50 });
    expect(mixed.valueAxis.ticks.map((tick) => tick.value)).toEqual([-10, 0, 10, 20, 30, 40]);

    const fractional = createChartRenderViewModel({
      chart: {},
      data: {
        categories: ["Jan", "Feb"],
        series: [{ name: "Rate", values: [0.12, 0.38] }],
        source,
      },
      fallbackTitle: "Chart 1",
    });
    expect(fractional.valueAxis).toMatchObject({ max: 0.4, min: 0, span: 0.4 });
    expect(fractional.valueAxis.ticks.map((tick) => tick.value)).toEqual([0, 0.1, 0.2, 0.3, 0.4]);
  });

  it("applies explicit value-axis bounds and major units", () => {
    const model = createChartRenderViewModel({
      chart: {
        axes: {
          primaryValue: {
            majorUnit: 5,
            maximum: 25,
            minimum: 5,
          },
        },
      },
      data: {
        categories: ["Jan", "Feb"],
        series: [{ name: "Sales", values: [10, 20] }],
        source,
      },
      fallbackTitle: "Chart 1",
    });

    expect(model.valueAxis).toMatchObject({
      baseline: 5,
      baselineRatio: 0,
      max: 25,
      min: 5,
      span: 20,
    });
    expect(model.valueAxis.ticks.map((tick) => tick.value)).toEqual([5, 10, 15, 20, 25]);
  });

  it("uses a custom value formatter for tick and data labels", () => {
    const model = createChartRenderViewModel({
      chart: {},
      data: {
        categories: ["Jan"],
        series: [{ name: "Sales", values: [10] }],
        source,
      },
      fallbackTitle: "Chart 1",
      formatValue: (value) => `${value.toFixed(1)}€`,
    });

    expect(model.valueAxis.ticks.map((tick) => tick.label))
      .toEqual(["0.0€", "2.0€", "4.0€", "6.0€", "8.0€", "10.0€"]);
    if (model.kind !== "column") {
      throw new Error("Expected column chart render model");
    }
    expect(model.columnGroups[0]?.bars[0]?.valueLabel).toBe("10.0€");
  });

  it("propagates chart display options with defaults", () => {
    const data: ResolvedChartData = {
      categories: ["Jan", "Feb"],
      series: [{ name: "Sales", values: [10, 20] }],
      source,
    };

    const defaults = createChartRenderViewModel({
      chart: {},
      data,
      fallbackTitle: "Chart 1",
    });
    expect(defaults).toMatchObject({
      dataLabelOptions: {
        position: "auto",
        separator: ", ",
        showCategoryName: false,
        showLegendKey: false,
        showPercentage: false,
        showSeriesName: false,
        showValue: true,
      },
      dataLabels: false,
      showCategoryAxis: true,
      showGridlines: true,
      showValueAxis: true,
    });

    const configured = createChartRenderViewModel({
      chart: {
        dataLabels: true,
        showCategoryAxis: false,
        showGridlines: false,
        showValueAxis: false,
      },
      data,
      fallbackTitle: "Chart 1",
    });
    expect(configured).toMatchObject({
      dataLabels: true,
      showCategoryAxis: false,
      showGridlines: false,
      showValueAxis: false,
    });
    if (configured.kind !== "column") {
      throw new Error("Expected column chart render model");
    }
    expect(configured.columnGroups[0]?.bars[0]?.valueLabel).toBe("10");
  });

  it("composes formatted data-label content with the configured separator", () => {
    const model = createChartRenderViewModel({
      chart: {
        dataLabelOptions: {
          numberFormat: "$0.0",
          position: "insideEnd",
          separator: "\n",
          showCategoryName: true,
          showLegendKey: true,
          showSeriesName: true,
          showValue: true,
        },
        dataLabels: true,
      },
      data: {
        categories: ["Jan"],
        series: [{ name: "Sales", values: [10] }],
        source,
      },
      fallbackTitle: "Chart 1",
    });

    expect(model.dataLabelOptions).toEqual({
      numberFormat: "$0.0",
      position: "insideEnd",
      separator: "\n",
      showCategoryName: true,
      showLegendKey: true,
      showPercentage: false,
      showSeriesName: true,
      showValue: true,
    });
    expect(model.kind === "column" ? model.columnGroups[0]?.bars[0]?.dataLabelText : null)
      .toBe("Sales\nJan\n$10.0");
  });

  it("formats pie percentages and derives outside callout geometry", () => {
    const model = createChartRenderViewModel({
      chart: {
        dataLabelOptions: {
          numberFormat: "0.0%",
          position: "callout",
          separator: " · ",
          showCategoryName: true,
          showPercentage: true,
          showValue: false,
        },
        dataLabels: true,
        type: "pie",
      },
      data: {
        categories: ["North", "South"],
        series: [{ name: "Sales", values: [1, 2] }],
        source,
      },
      fallbackTitle: "Chart 1",
    });

    if (model.kind !== "pie") {
      throw new Error("Expected pie chart render model");
    }
    expect(model.slices[0]).toMatchObject({
      dataLabelText: "North · 33.3%",
      labelAlign: "left",
    });
    expect(model.slices[0]?.labelXRatio).toBeGreaterThan(0.5);
    expect(model.slices[0]?.leaderLine).toContain("M ");
  });

  it("derives bar and line render variants from the same resolved data", () => {
    const data: ResolvedChartData = {
      categories: ["Jan", "Feb", "Mar"],
      series: [
        { name: "Sales", values: [10, null, 30] },
        { name: "Cost", values: [2, 4, 6] },
      ],
      source,
    };

    const bar = createChartRenderViewModel({
      chart: { type: "bar" },
      data,
      fallbackTitle: "Chart 1",
    });
    expect(bar).toMatchObject({
      chartType: "bar",
      kind: "bar",
      status: "ready",
    });
    expect(bar.kind === "bar" ? bar.barGroups[2]?.bars[0] : null).toMatchObject({
      heightRatio: 1,
      leftRatio: 0,
      seriesName: "Sales",
      value: 30,
      widthRatio: 1,
    });

    const line = createChartRenderViewModel({
      chart: { type: "line" },
      data,
      fallbackTitle: "Chart 1",
    });
    expect(line).toMatchObject({
      chartType: "line",
      kind: "line",
      status: "ready",
    });
    if (line.kind !== "line") {
      throw new Error("Expected line chart render model");
    }
    expect(line.lineSeries[0]).toMatchObject({
      color: "#4285f4",
      name: "Sales",
      segments: ["M 0 0.6667", "M 1 0"],
    });
    expect(line.lineSeries[1]?.segments).toEqual(["M 0 0.9333 L 0.5 0.8667 L 1 0.8"]);
  });

  it("derives mixed categorical marks against independent primary and secondary axes", () => {
    const model = createChartRenderViewModel({
      chart: {
        axes: {
          primaryValue: { majorUnit: 100, maximum: 200, minimum: 0 },
          secondaryCategory: { labelRotation: -45, position: "top", reverse: true },
          secondaryValue: { majorUnit: 0.5, maximum: 1, minimum: 0 },
        },
        type: "column",
      },
      data: {
        categories: ["Jan", "Feb"],
        series: [
          { name: "Revenue", values: [100, 200] },
          {
            axisGroup: "secondary",
            chartType: "line",
            name: "Margin",
            values: [0.25, 0.5],
          },
        ],
        source,
      },
      fallbackTitle: "Chart 1",
    });

    expect(model).toMatchObject({
      chartType: "column",
      categoryAxis: {
        labelRotation: 0,
        labels: [
          { categoryIndex: 0, label: "Jan", xRatio: 0.25 },
          { categoryIndex: 1, label: "Feb", xRatio: 0.75 },
        ],
        position: "bottom",
        reverse: false,
      },
      kind: "combo",
      secondaryCategoryAxis: {
        labelRotation: -45,
        labels: [
          { categoryIndex: 0, label: "Jan", xRatio: 0.75 },
          { categoryIndex: 1, label: "Feb", xRatio: 0.25 },
        ],
        position: "top",
        reverse: true,
      },
      secondaryValueAxis: {
        max: 1,
        min: 0,
        ticks: [
          { label: "0", value: 0, yRatio: 1 },
          { label: "0.5", value: 0.5, yRatio: 0.5 },
          { label: "1", value: 1, yRatio: 0 },
        ],
      },
      valueAxis: {
        max: 200,
        min: 0,
        ticks: [
          { label: "0", value: 0, yRatio: 1 },
          { label: "100", value: 100, yRatio: 0.5 },
          { label: "200", value: 200, yRatio: 0 },
        ],
      },
    });
    if (model.kind !== "combo") {
      throw new Error("Expected combo chart render model");
    }
    expect(model.columnGroups[1]?.bars[0]).toMatchObject({
      axisGroup: "primary",
      heightRatio: 1,
      seriesIndex: 0,
      value: 200,
    });
    expect(model.lineSeries[0]).toMatchObject({
      axisGroup: "secondary",
      index: 1,
      points: [
        { value: 0.25, xRatio: 0.75, yRatio: 0.75 },
        { value: 0.5, xRatio: 0.25, yRatio: 0.5 },
      ],
    });
  });

  it("uses combo rendering when a same-type series targets the secondary axis", () => {
    const model = createChartRenderViewModel({
      chart: { type: "column" },
      data: {
        categories: ["Jan"],
        series: [
          { name: "Revenue", values: [100] },
          { axisGroup: "secondary", name: "Rate", values: [0.2] },
        ],
        source,
      },
      fallbackTitle: "Chart 1",
    });

    expect(model.kind).toBe("combo");
    expect(model.kind === "combo"
      ? model.columnGroups[0]?.bars.map((bar) => bar.axisGroup)
      : null).toEqual(["primary", "secondary"]);
  });

  it("overlays secondary-axis scatter series with an independent numeric X-axis", () => {
    const model = createChartRenderViewModel({
      chart: {
        axes: {
          primaryValue: { maximum: 200, minimum: 0 },
          secondaryCategory: { majorUnit: 100, maximum: 300, minimum: 100 },
          secondaryValue: { maximum: 100, minimum: 0 },
        },
        type: "column",
      },
      data: {
        categories: ["Jan", "Feb"],
        series: [
          { name: "Revenue", values: [100, 200] },
          {
            axisGroup: "secondary",
            chartType: "scatter",
            name: "Conversion",
            values: [20, 80],
            xValues: [120, 260],
          },
        ],
        source,
      },
      fallbackTitle: "Chart 1",
    });

    expect(model.kind).toBe("combo");
    if (model.kind !== "combo") {
      throw new Error("Expected combo chart render model");
    }
    expect(model.secondaryCategoryAxis).toBeUndefined();
    expect(model.secondaryXAxis).toMatchObject({
      max: 300,
      min: 100,
      ticks: [
        { value: 100, xRatio: 0 },
        { value: 200, xRatio: 0.5 },
        { value: 300, xRatio: 1 },
      ],
    });
    expect(model.scatterSeries[0]).toMatchObject({
      axisGroup: "secondary",
      index: 1,
      points: [
        { value: 20, xRatio: 0.1, xValue: 120, yRatio: 0.8 },
        { value: 80, xRatio: 0.8, xValue: 260 },
      ],
    });
    expect(model.scatterSeries[0]?.points[1]?.yRatio).toBeCloseTo(0.2);
  });

  it("renders dual-axis scatter combinations with independent numeric axes and lines", () => {
    const model = createChartRenderViewModel({
      chart: {
        axes: {
          primaryCategory: { majorUnit: 5, maximum: 10, minimum: 0 },
          primaryValue: { majorUnit: 50, maximum: 100, minimum: 0 },
          secondaryCategory: { majorUnit: 100, maximum: 300, minimum: 100 },
          secondaryValue: { majorUnit: 0.5, maximum: 1, minimum: 0 },
        },
        series: [
          {
            sourceIndex: 0,
            style: {
              line: { color: "#7c3aed", dash: "dash", width: 3 },
            },
          },
          { sourceIndex: 1 },
        ],
        type: "scatter",
      },
      data: {
        categories: ["First", "Second"],
        series: [
          {
            name: "Primary",
            values: [20, 80],
            xValues: [1, 9],
          },
          {
            axisGroup: "secondary",
            name: "Secondary",
            values: [0.2, 0.8],
            xValues: [120, 260],
          },
        ],
        source,
      },
      fallbackTitle: "Chart 1",
    });

    expect(model.kind).toBe("combo");
    if (model.kind !== "combo") {
      throw new Error("Expected dual-axis scatter combo render model");
    }
    expect(model).toMatchObject({
      chartType: "scatter",
      orientation: "vertical",
      primaryXAxis: {
        max: 10,
        min: 0,
        ticks: [
          { value: 0, xRatio: 0 },
          { value: 5, xRatio: 0.5 },
          { value: 10, xRatio: 1 },
        ],
      },
      secondaryValueAxis: { max: 1, min: 0 },
      secondaryXAxis: {
        max: 300,
        min: 100,
        ticks: [
          { value: 100, xRatio: 0 },
          { value: 200, xRatio: 0.5 },
          { value: 300, xRatio: 1 },
        ],
      },
    });
    expect(model.scatterSeries[0]).toMatchObject({
      axisGroup: "primary",
      segments: ["M 0.1 0.8 L 0.9 0.2"],
      style: {
        line: {
          color: "#7c3aed",
          dashArray: "12 6",
          visible: true,
          width: 3,
        },
      },
    });
    expect(model.scatterSeries[1]).toMatchObject({
      axisGroup: "secondary",
      points: [
        { value: 0.2, xRatio: 0.1, xValue: 120, yRatio: 0.8 },
        { value: 0.8, xRatio: 0.8, xValue: 260 },
      ],
      segments: ["M 0.1 0.8 L 0.8 0.2"],
    });
    expect(model.scatterSeries[1]?.points[1]?.yRatio).toBeCloseTo(0.2);
  });

  it("renders horizontal bar and line combinations against horizontal value axes", () => {
    const model = createChartRenderViewModel({
      chart: {
        axes: {
          primaryValue: { maximum: 100, minimum: 0 },
          secondaryCategory: { position: "right", reverse: true },
          secondaryValue: { maximum: 100, minimum: 0 },
        },
        type: "bar",
      },
      data: {
        categories: ["Jan", "Feb"],
        series: [
          { name: "Revenue", values: [50, 100] },
          {
            axisGroup: "secondary",
            chartType: "line",
            name: "Conversion",
            values: [20, 80],
          },
        ],
        source,
      },
      fallbackTitle: "Chart 1",
    });

    expect(model.kind).toBe("combo");
    if (model.kind !== "combo") {
      throw new Error("Expected combo chart render model");
    }
    expect(model).toMatchObject({
      categoryAxis: { position: "left", reverse: false },
      chartType: "bar",
      orientation: "horizontal",
      secondaryCategoryAxis: { position: "right", reverse: true },
      secondaryValueAxis: { max: 100, min: 0 },
    });
    expect(model.barGroups[0]?.bars[0]).toMatchObject({
      axisGroup: "primary",
      leftRatio: 0,
      value: 50,
      widthRatio: 0.5,
    });
    expect(model.lineSeries[0]).toMatchObject({
      axisGroup: "secondary",
      baselineXRatio: 0,
      points: [
        { value: 20, xRatio: 0.2, yRatio: 0.75 },
        { value: 80, xRatio: 0.8, yRatio: 0.25 },
      ],
      segments: ["M 0.2 0.75 L 0.8 0.25"],
    });
  });

  it("formats value-axis ticks and anchors columns at an explicit crossing value", () => {
    const model = createChartRenderViewModel({
      chart: {
        axes: {
          primaryValue: {
            crossesAt: 25,
            majorUnit: 25,
            maximum: 100,
            minimum: 0,
            numberFormat: "$0.0",
          },
        },
        type: "column",
      },
      data: {
        categories: ["Jan"],
        series: [{ name: "Revenue", values: [75] }],
        source,
      },
      fallbackTitle: "Chart 1",
    });

    expect(model.valueAxis).toMatchObject({
      baseline: 25,
      baselineRatio: 0.25,
      crossingValue: 25,
      crossingXRatio: 0.25,
      crossingYRatio: 0.75,
      numberFormat: "$0.0",
      scale: "linear",
      ticks: [
        { isBaseline: false, label: "$0.0", value: 0 },
        { isBaseline: true, label: "$25.0", value: 25 },
        { isBaseline: false, label: "$50.0", value: 50 },
        { isBaseline: false, label: "$75.0", value: 75 },
        { isBaseline: false, label: "$100.0", value: 100 },
      ],
    });
    expect(model.kind === "column" ? model.columnGroups[0]?.bars[0] : null).toMatchObject({
      direction: "positive",
      heightRatio: 0.5,
      topRatio: 0.25,
      value: 75,
    });
  });

  it("uses logarithmic value and scatter axes while omitting nonpositive points", () => {
    const line = createChartRenderViewModel({
      chart: {
        axes: {
          primaryValue: {
            logarithmic: true,
            logBase: 10,
            maximum: 1_000,
            minimum: 1,
            numberFormat: "0.0",
          },
        },
        type: "line",
      },
      data: {
        categories: ["A", "B", "C", "D", "E"],
        series: [{ name: "Revenue", values: [1, 10, 100, 1_000, 0] }],
        source,
      },
      fallbackTitle: "Chart 1",
    });

    expect(line.valueAxis).toMatchObject({
      baseline: 1,
      invalidValueCount: 1,
      logBase: 10,
      max: 1_000,
      min: 1,
      scale: "logarithmic",
      ticks: [
        { label: "1.0", value: 1, yRatio: 1 },
        { label: "10.0", value: 10 },
        { label: "100.0", value: 100 },
        { label: "1000.0", value: 1_000, yRatio: 0 },
      ],
    });
    if (line.kind !== "line") {
      throw new Error("Expected line chart render model");
    }
    expect(line.lineSeries[0]?.points).toMatchObject([
      { value: 1, yRatio: 1 },
      { value: 10 },
      { value: 100 },
      { value: 1_000, yRatio: 0 },
      { value: null },
    ]);
    expect(line.lineSeries[0]?.points[1]?.yRatio).toBeCloseTo(2 / 3);
    expect(line.lineSeries[0]?.points[2]?.yRatio).toBeCloseTo(1 / 3);

    const scatter = createChartRenderViewModel({
      chart: {
        axes: {
          primaryCategory: {
            crossesAt: 10,
            logarithmic: true,
            logBase: 10,
            maximum: 1_000,
            minimum: 1,
          },
          primaryValue: { crossesAt: 5, maximum: 10, minimum: 0 },
        },
        type: "scatter",
      },
      data: {
        categories: ["A", "B", "C"],
        series: [{
          name: "Revenue",
          values: [2, 5, 8],
          xValues: [1, 10, 1_000],
        }],
        source,
      },
      fallbackTitle: "Chart 1",
    });
    if (scatter.kind !== "scatter") {
      throw new Error("Expected scatter chart render model");
    }
    expect(scatter.xAxis).toMatchObject({
      crossingValue: 10,
      scale: "logarithmic",
    });
    expect(scatter.xAxis.crossingXRatio).toBeCloseTo(1 / 3);
    expect(scatter.valueAxis).toMatchObject({
      crossingValue: 5,
      crossingYRatio: 0.5,
    });
    expect(scatter.scatterSeries[0]?.points).toMatchObject([
      { xRatio: 0, xValue: 1 },
      { xValue: 10 },
      { xRatio: 1, xValue: 1_000 },
    ]);
    expect(scatter.scatterSeries[0]?.points[1]?.xRatio).toBeCloseTo(1 / 3);

    const categoryScatter = createChartRenderViewModel({
      chart: {
        axes: {
          primaryCategory: {
            crossesAt: 10,
            logarithmic: true,
            maximum: 1_000,
            minimum: 1,
          },
        },
        type: "scatter",
      },
      data: {
        categories: ["1", "10", "1000"],
        series: [{ name: "Revenue", values: [2, 5, 8] }],
        source,
      },
      fallbackTitle: "Chart 1",
    });
    expect(
      categoryScatter.kind === "scatter"
        ? categoryScatter.scatterSeries[0]?.points[1]?.xRatio
        : null,
    ).toBeCloseTo(1 / 3);
  });

  it("derives area fill paths and preserves gaps between contiguous points", () => {
    const model = createChartRenderViewModel({
      chart: { type: "area" },
      data: {
        categories: ["Jan", "Feb", "Mar", "Apr"],
        series: [{ name: "Sales", values: [10, 20, null, 15] }],
        source,
      },
      fallbackTitle: "Chart 1",
    });

    expect(model).toMatchObject({
      chartType: "area",
      kind: "area",
      status: "ready",
    });
    if (model.kind !== "area") {
      throw new Error("Expected area chart render model");
    }
    expect(model.areaSeries[0]?.segments).toEqual([
      "M 0 0.5 L 0.3333 0",
      "M 1 0.25",
    ]);
    expect(model.areaSeries[0]?.areas).toEqual([
      "M 0 1 L 0 0.5 L 0.3333 0 L 0.3333 1 Z",
      "M 1 1 L 1 0.25 L 1 1 Z",
    ]);
  });

  it("keeps Pie single-series and preserves single-ring Doughnut geometry", () => {
    const data: ResolvedChartData = {
      categories: ["North", "South", "West"],
      series: [
        { name: "Sales", values: [20, -30, 0] },
        { name: "Cost", values: [4, 6, 8] },
      ],
      source,
    };
    const pie = createChartRenderViewModel({
      chart: { dataLabels: true, type: "pie" },
      data,
      fallbackTitle: "Chart 1",
      formatValue: (value) => `$${value}`,
    });

    expect(pie).toMatchObject({
      chartType: "pie",
      kind: "pie",
      legendItems: [
        { categoryIndex: 0, name: "North", seriesIndex: 0 },
        { categoryIndex: 1, name: "South", seriesIndex: 0 },
      ],
      status: "ready",
    });
    if (pie.kind !== "pie") {
      throw new Error("Expected pie chart render model");
    }
    expect(pie.series).toHaveLength(1);
    expect(pie.slices).toHaveLength(2);
    expect(pie.slices[0]).toMatchObject({
      categoryIndex: 0,
      endRatio: 0.4,
      percentage: 0.4,
      percentageLabel: "40%",
      startRatio: 0,
      value: 20,
      valueLabel: "$20",
    });
    expect(pie.slices[1]).toMatchObject({
      categoryIndex: 1,
      endRatio: 1,
      percentage: 0.6,
      startRatio: 0.4,
      value: -30,
      valueLabel: "$-30",
    });
    expect(pie.slices[0]?.path).toContain("A 1 1");

    const doughnut = createChartRenderViewModel({
      chart: { type: "doughnut" },
      data: { ...data, series: data.series.slice(0, 1) },
      fallbackTitle: "Chart 1",
    });
    expect(doughnut).toMatchObject({
      chartType: "doughnut",
      innerRadiusRatio: 0.58,
      kind: "doughnut",
      status: "ready",
    });
    expect(doughnut.kind === "doughnut" ? doughnut.slices[0]?.path : "")
      .toContain("A 0.58 0.58");
    expect(doughnut.kind === "doughnut" ? doughnut.slices[0] : null)
      .toMatchObject({ innerRadiusRatio: 0.58, outerRadiusRatio: 1 });
  });

  it("renders multi-series Doughnut charts as percentage-independent concentric rings", () => {
    const model = createChartRenderViewModel({
      chart: {
        dataLabelOptions: { showPercentage: true, showSeriesName: true },
        dataLabels: true,
        type: "doughnut",
      },
      data: {
        categories: ["A", "B"],
        series: [
          { name: "Inner", values: [10, 30] },
          { name: "Outer", values: [30, 20] },
        ],
        source,
      },
      fallbackTitle: "Doughnut",
    });

    if (model.kind !== "doughnut") throw new Error("Expected Doughnut chart");
    expect(model.slices).toHaveLength(4);
    expect(model.slices.filter((slice) => slice.seriesIndex === 0)).toMatchObject([
      {
        dataLabelText: "Inner, 10, 25%",
        innerRadiusRatio: 0.58,
        outerRadiusRatio: 0.79,
        percentage: 0.25,
      },
      { percentage: 0.75 },
    ]);
    expect(model.slices.filter((slice) => slice.seriesIndex === 1)).toMatchObject([
      {
        dataLabelText: "Outer, 30, 60%",
        innerRadiusRatio: 0.79,
        outerRadiusRatio: 1,
        percentage: 0.6,
      },
      { percentage: 0.4 },
    ]);
    expect(model.slices[0]?.path).toContain("A 0.79 0.79");
    expect(model.slices[2]?.path).toContain("A 1 1");
    expect(model.legendItems).toMatchObject([
      { categoryIndex: 0, name: "A" },
      { categoryIndex: 1, name: "B" },
    ]);
  });

  it("uses logical category identity for projected circular colors and legends", () => {
    const model = createChartRenderViewModel({
      chart: {
        categoryStyles: [
          { color: "#aa0000" },
          { color: "#00aa00" },
          { color: "#0000aa" },
        ],
        style: { palette: ["#111111", "#222222", "#333333"] },
        type: "pie",
      },
      data: {
        categories: ["A", "C"],
        categoryIndexes: [0, 2],
        series: [{ name: "Sales", values: [10, 30] }],
        source,
      },
      fallbackTitle: "Pie",
    });

    if (model.kind !== "pie") throw new Error("Expected Pie chart");
    expect(model.slices).toMatchObject([
      { categoryIndex: 0, categoryName: "A", color: "#aa0000" },
      { categoryIndex: 2, categoryName: "C", color: "#0000aa" },
    ]);
    expect(model.legendItems).toMatchObject([
      { categoryIndex: 0, color: "#aa0000", name: "A" },
      { categoryIndex: 2, color: "#0000aa", name: "C" },
    ]);

    const paletteModel = createChartRenderViewModel({
      chart: {
        categoryStyles: [{ color: "#aa0000" }],
        style: { palette: ["#111111", "#222222", "#333333"] },
        type: "pie",
      },
      data: {
        categories: ["A", "C"],
        categoryIndexes: [0, 2],
        series: [{ name: "Sales", values: [10, 30] }],
        source,
      },
      fallbackTitle: "Pie",
    });
    expect(paletteModel.kind === "pie"
      ? paletteModel.slices.map((slice) => slice.color)
      : []).toEqual(["#aa0000", "#333333"]);
  });

  it("colors slices from categoryStyles overrides and falls back per category", () => {
    const model = createChartRenderViewModel({
      chart: {
        categoryStyles: [{}, { color: "#112233" }],
        type: "pie",
      },
      data: {
        categories: ["North", "South", "West"],
        series: [{ name: "Sales", values: [20, 30, 50] }],
        source,
      },
      fallbackTitle: "Chart 1",
    });

    if (model.kind !== "pie") {
      throw new Error("Expected pie chart render model");
    }
    expect(model.slices.map((slice) => slice.color)).toEqual([
      "#4285f4",
      "#112233",
      "#fbbc04",
    ]);
    expect(model.legendItems.map((item) => item.color)).toEqual([
      "#4285f4",
      "#112233",
      "#fbbc04",
    ]);
  });

  it("derives scatter points from numeric categories and falls back to ordinal positions", () => {
    const numeric = createChartRenderViewModel({
      chart: { type: "scatter" },
      data: {
        categories: ["10", "20", "40"],
        series: [{ name: "Sales", values: [5, null, 15] }],
        source,
      },
      fallbackTitle: "Chart 1",
    });
    expect(numeric).toMatchObject({
      chartType: "scatter",
      kind: "scatter",
      status: "ready",
      xAxis: { max: 40, min: 0, span: 40 },
    });
    if (numeric.kind !== "scatter") {
      throw new Error("Expected scatter chart render model");
    }
    expect(numeric.scatterSeries[0]?.points).toMatchObject([
      { xLabel: "10", xRatio: 0.25, xValue: 10 },
      { xLabel: "20", xRatio: 0.5, xValue: 20 },
      { xLabel: "40", xRatio: 1, xValue: 40 },
    ]);

    const ordinal = createChartRenderViewModel({
      chart: { type: "scatter" },
      data: {
        categories: ["North", "South"],
        series: [{ name: "Sales", values: [5, 10] }],
        source,
      },
      fallbackTitle: "Chart 1",
    });
    expect(ordinal.kind === "scatter" ? ordinal.scatterSeries[0]?.points : null)
      .toMatchObject([
        { categoryName: "North", xLabel: "1", xRatio: 0.5, xValue: 1 },
        { categoryName: "South", xLabel: "2", xRatio: 1, xValue: 2 },
      ]);
  });

  it("advertises every core chart type as renderable", () => {
    expect(SUPPORTED_CHART_RENDER_TYPES).toEqual([
      "column",
      "bar",
      "line",
      "area",
      "pie",
      "doughnut",
      "scatter",
      "bubble",
    ]);
    expect(SUPPORTED_CHART_RENDER_TYPES.every(isSupportedChartRenderType)).toBe(true);
  });

  it("derives area-proportional bubble points and omits invalid sizes", () => {
    const model = createChartRenderViewModel({
      chart: {
        dataOptions: { blankCellMode: "zero" },
        type: "bubble",
      },
      data: {
        categories: ["A", "B", "C", "D", "E", "F", "G"],
        series: [{
          bubbleSizes: [100, 25, 0, -10, null, 10, 10, 10],
          name: "Population",
          values: [10, 20, 30, 40, 50, null, 60, 1_000],
          xValues: [1, 2, 3, 4, 5, 6, null, 100],
        }],
        source,
      },
      fallbackTitle: "Chart 1",
    });

    expect(model).toMatchObject({
      chartType: "bubble",
      kind: "bubble",
      status: "ready",
      valueAxis: { max: 20, min: 0 },
      xAxis: { max: 2, min: 0 },
    });
    if (model.kind !== "bubble") throw new Error("Expected bubble chart render model");
    expect(model.bubbleSeries[0]?.points).toMatchObject([
      {
        bubbleSize: 100,
        categoryIndex: 0,
        radiusRatio: 1,
        value: 10,
        xValue: 1,
      },
      {
        bubbleSize: 25,
        categoryIndex: 1,
        radiusRatio: 0.5,
        value: 20,
        xValue: 2,
      },
    ]);

    const missingRanges = createChartRenderViewModel({
      chart: { type: "bubble" },
      data: {
        categories: ["A"],
        series: [{ name: "Population", values: [10] }],
        source,
      },
      fallbackTitle: "Chart 1",
    });
    expect(missingRanges).toMatchObject({
      emptyReason: "missingBubbleMapping",
      kind: "bubble",
      status: "empty",
    });

    const nonPositiveSizes = createChartRenderViewModel({
      chart: { type: "bubble" },
      data: {
        categories: ["A"],
        series: [{
          bubbleSizes: [0],
          name: "Population",
          values: [10],
          xValues: [1],
        }],
        source,
      },
      fallbackTitle: "Chart 1",
    });
    expect(nonPositiveSizes).toMatchObject({
      emptyReason: "missingValues",
      kind: "bubble",
      status: "empty",
    });
  });

  it("maps independently projected Bubble values back to logical categories", () => {
    const model = createChartRenderViewModel({
      chart: { type: "bubble" },
      data: {
        categories: ["A", "B", "C"],
        categoryIndexes: [0, 1, 2],
        series: [{
          bubbleSizes: [100, 300],
          name: "Projected",
          pointIndexes: [0, 2],
          values: [10, 30],
          xValues: [1, 3],
        }, {
          bubbleSizes: [1000, 1200, 1300],
          name: "Complete",
          pointIndexes: [0, 1, 2],
          values: [110, 120, 130],
          xValues: [11, 12, 13],
        }],
        source,
      },
      fallbackTitle: "Bubble",
    });

    if (model.kind !== "bubble") throw new Error("Expected Bubble chart");
    expect(model.bubbleSeries[0]?.points).toMatchObject([
      { categoryIndex: 0, categoryName: "A", value: 10, xValue: 1 },
      { categoryIndex: 2, categoryName: "C", value: 30, xValue: 3 },
    ]);
    expect(model.bubbleSeries[1]?.points).toMatchObject([
      { categoryIndex: 0, categoryName: "A" },
      { categoryIndex: 1, categoryName: "B" },
      { categoryIndex: 2, categoryName: "C" },
    ]);
  });

  it("normalizes fractional bubble sizes against the largest rendered bubble", () => {
    const model = createChartRenderViewModel({
      chart: { type: "bubble" },
      data: {
        categories: ["A", "B"],
        series: [{
          bubbleSizes: [0.25, 0.0625],
          name: "Population",
          values: [10, 20],
          xValues: [1, 2],
        }],
        source,
      },
      fallbackTitle: "Chart 1",
    });

    if (model.kind !== "bubble") throw new Error("Expected bubble chart render model");
    expect(model.bubbleSeries[0]?.points.map((point) => point.radiusRatio))
      .toEqual([1, 0.5]);
  });

  it("uses the inferred Bubble Y source style instead of the effective render index", () => {
    const model = createChartRenderViewModel({
      chart: {
        type: "bubble",
        seriesStyles: [{
          line: { color: "#111111", width: 7 },
        }, {
          fill: { transparency: 0.25 },
          line: { color: "#abcdef", width: 3 },
        }],
      },
      data: {
        categories: ["A"],
        series: [{
          bubbleSizes: [4],
          name: "Y",
          sourceIndex: 1,
          values: [10],
          xValues: [2],
        }],
        source,
      },
      fallbackTitle: "Chart 1",
    });

    if (model.kind !== "bubble") throw new Error("Expected bubble chart render model");
    expect(model.bubbleSeries[0]).toMatchObject({
      index: 0,
      style: {
        fill: { opacity: 0.75 },
        line: { color: "#abcdef", width: 3 },
      },
    });
  });

  it("uses stable Bubble presentation identity after a prior explicit series is hidden", () => {
    const chart: ChartSheetObjectSpec = {
      series: [{
        bubbleSizeSource: {
          range: { start: { row: 1, col: 3 }, end: { row: 2, col: 3 } },
          sheetId: "sheet-a",
        },
        sourceIndex: 1,
        style: {
          fill: { color: "#111111", transparency: 0.1 },
          line: { color: "#222222", width: 2 },
          marker: { shape: "square", size: 6 },
        },
        valuesSource: {
          range: { start: { row: 1, col: 2 }, end: { row: 2, col: 2 } },
          sheetId: "sheet-a",
        },
        xValuesSource: {
          range: { start: { row: 1, col: 1 }, end: { row: 2, col: 1 } },
          sheetId: "sheet-a",
        },
      }, {
        bubbleSizeSource: {
          range: { start: { row: 1, col: 3 }, end: { row: 2, col: 3 } },
          sheetId: "sheet-b",
        },
        sourceIndex: 1,
        style: {
          fill: { color: "#333333", transparency: 0.25 },
          line: { color: "#444444", width: 4 },
          marker: { shape: "diamond", size: 10 },
        },
        valuesSource: {
          range: { start: { row: 1, col: 2 }, end: { row: 2, col: 2 } },
          sheetId: "sheet-b",
        },
        xValuesSource: {
          range: { start: { row: 1, col: 1 }, end: { row: 2, col: 1 } },
          sheetId: "sheet-b",
        },
      }],
      type: "bubble",
    };
    const model = createChartRenderViewModel({
      chart,
      data: {
        categories: ["A"],
        series: [{
          bubbleSizes: [100],
          name: "Visible",
          presentationIndex: 1,
          sourceIndex: 1,
          values: [10],
          xValues: [1],
        }],
        source,
      },
      fallbackTitle: "Chart 1",
    });

    if (model.kind !== "bubble") throw new Error("Expected bubble chart render model");
    expect(model.bubbleSeries[0]).toMatchObject({
      color: "#333333",
      index: 0,
      style: {
        fill: { color: "#333333", opacity: 0.75 },
        line: { color: "#444444", width: 4 },
        marker: { shape: "diamond", size: 10 },
      },
    });
    expect(getChartSeriesColor(chart, {
      name: "Visible",
      presentationIndex: 1,
      sourceIndex: 1,
      values: [10],
    }, 0)).toBe("#333333");
  });

  it("prefers PivotChart semantic identity over a shifted source index", () => {
    const chart: ChartSheetObjectSpec = {
      pivotChart: true,
      series: [{
        color: "#111111",
        semanticKey: "apple-key",
        sourceIndex: 0,
        style: { line: { dash: "dash", width: 7 } },
      }, {
        color: "#222222",
        semanticKey: "pear-key",
        sourceIndex: 1,
        style: { line: { dash: "dot", width: 3 } },
      }],
      source: {
        kind: "pivotTableResult",
        orientation: "columns",
        pivotTableId: "pivot-1",
      },
      type: "line",
    };
    const model = createChartRenderViewModel({
      chart,
      data: {
        categories: ["East", "West"],
        series: [{
          name: "Pears",
          semanticKey: "pear-key",
          sourceIndex: 0,
          values: [20, 7],
        }],
        source: chart.source!,
      },
      fallbackTitle: "PivotChart",
    });

    expect(model.series[0]).toMatchObject({
      color: "#222222",
      name: "Pears",
      style: { line: { dash: "dot", width: 3 } },
    });
    expect(getChartSeriesColor(chart, {
      name: "Pears",
      semanticKey: "pear-key",
      sourceIndex: 0,
      values: [20, 7],
    }, 0)).toBe("#222222");
  });

  it("keeps Line and Area styles bound to projected presentation identity", () => {
    for (const type of ["line", "area"] as const) {
      const model = createChartRenderViewModel({
        chart: {
          series: [{
            sourceIndex: 0,
            style: { line: { dash: "dash", width: 7 } },
          }, {
            sourceIndex: 1,
            style: { line: { dash: "dot", width: 3 } },
          }],
          type,
        },
        data: {
          categories: ["A", "B"],
          series: [{
            name: "Visible",
            presentationIndex: 1,
            sourceIndex: 1,
            values: [30, 40],
          }],
          source,
        },
        fallbackTitle: "Chart",
      });
      expect(model.series[0]?.style.line).toMatchObject({
        dash: "dot",
        width: 3,
      });
    }
  });

  it("keeps positional presentation for range-backed series beside source-index series", () => {
    const chart: ChartSheetObjectSpec = {
      series: [
        {
          color: "#111111",
          valuesSource: {
            range: { start: { row: 1, col: 3 }, end: { row: 2, col: 3 } },
            sheetId: "sheet-1",
          },
        },
        { color: "#222222", sourceIndex: 0 },
      ],
    };
    const data: ResolvedChartData = {
      categories: ["Jan", "Feb"],
      series: [
        { name: "External", values: [7, 8] },
        { name: "Source", sourceIndex: 0, values: [10, 20] },
      ],
      source,
    };

    const model = createChartRenderViewModel({
      chart,
      data,
      fallbackTitle: "Chart 1",
    });

    expect(model.series.map((series) => series.color)).toEqual([
      "#111111",
      "#222222",
    ]);
    expect(data.series.map((series, index) => (
      getChartSeriesColor(chart, series, index)
    ))).toEqual(["#111111", "#222222"]);
  });

  it("uses per-series color overrides across render variants and legends", () => {
    const data: ResolvedChartData = {
      categories: ["Jan", "Feb"],
      series: [
        { name: "Sales", values: [10, 20] },
        { name: "Cost", values: [2, 4] },
      ],
      source,
    };

    const column = createChartRenderViewModel({
      chart: {
        seriesStyles: [
          { color: "#123456" },
          { color: "#ABC" },
        ],
        showLegend: true,
      },
      data,
      fallbackTitle: "Chart 1",
    });

    expect(column.series.map((series) => series.color)).toEqual(["#123456", "#aabbcc"]);
    expect(column.legendItems).toEqual([
      { color: "#123456", name: "Sales", seriesIndex: 0 },
      { color: "#aabbcc", name: "Cost", seriesIndex: 1 },
    ]);
    expect(column.kind === "column" ? column.columnGroups[0]?.bars : null).toMatchObject([
      { color: "#123456", seriesName: "Sales" },
      { color: "#aabbcc", seriesName: "Cost" },
    ]);

    const line = createChartRenderViewModel({
      chart: {
        type: "line",
        seriesStyles: [{ color: "#654321" }],
      },
      data,
      fallbackTitle: "Chart 1",
    });
    expect(line.kind === "line" ? line.lineSeries[0]?.color : null).toBe("#654321");
  });

  it("derives effective fill, line, and marker styles for each series", () => {
    const data: ResolvedChartData = {
      categories: ["Jan", "Feb"],
      series: [{ name: "Sales", values: [10, 20] }],
      source,
    };
    const line = createChartRenderViewModel({
      chart: {
        series: [{
          sourceIndex: 0,
          style: {
            fill: { color: "#FF8800", transparency: 0.35 },
            line: {
              color: "#7C3AED",
              dash: "dashDot",
              transparency: 0.25,
              width: 4,
            },
            marker: {
              fill: { color: "#FBBC04", transparency: 0.1 },
              line: { color: "#111827", width: 2 },
              shape: "diamond",
              size: 14,
            },
          },
        }],
        showLegend: true,
        type: "line",
      },
      data,
      fallbackTitle: "Chart 1",
    });

    if (line.kind !== "line") {
      throw new Error("Expected line chart render model");
    }
    expect(line.series[0]?.style).toEqual({
      fill: { color: "#ff8800", opacity: 0.65 },
      line: {
        color: "#7c3aed",
        dash: "dashDot",
        dashArray: "16 8 4 8",
        opacity: 0.75,
        visible: true,
        width: 4,
      },
      marker: {
        fill: { color: "#fbbc04", opacity: 0.9 },
        line: {
          color: "#111827",
          dash: "solid",
          opacity: 1,
          visible: true,
          width: 2,
        },
        shape: "diamond",
        size: 14,
        visible: true,
      },
    });
    expect(line.lineSeries[0]?.style).toEqual(line.series[0]?.style);
    expect(line.legendItems[0]?.color).toBe("#7c3aed");

    const column = createChartRenderViewModel({
      chart: {
        series: [{
          sourceIndex: 0,
          style: {
            fill: { color: "#FF8800", transparency: 0.35 },
            line: { color: "#7C3AED", dash: "dash", width: 3 },
          },
        }],
      },
      data,
      fallbackTitle: "Chart 1",
    });
    expect(column.kind === "column"
      ? column.columnGroups[0]?.bars[0]?.style
      : null).toMatchObject({
      fill: { color: "#ff8800", opacity: 0.65 },
      line: {
        color: "#7c3aed",
        dash: "dash",
        visible: true,
        width: 3,
      },
    });
    expect(column.legendItems[0]?.color).toBe("#ff8800");
  });

  it("normalizes mixed positive and negative values around a zero baseline", () => {
    const column = createChartRenderViewModel({
      chart: { type: "column" },
      data: {
        categories: ["Jan"],
        series: [
          { name: "Profit", values: [20] },
          { name: "Loss", values: [-10] },
        ],
        source,
      },
      fallbackTitle: "Chart 1",
    });

    expect(column.valueAxis).toMatchObject({
      max: 20,
      min: -10,
      span: 30,
    });
    expect(column.valueAxis.baselineRatio).toBeCloseTo(1 / 3);
    expect(column.valueAxis.baselineXRatio).toBeCloseTo(1 / 3);
    expect(column.valueAxis.baselineYRatio).toBeCloseTo(2 / 3);
    if (column.kind !== "column") {
      throw new Error("Expected column chart render model");
    }
    const [positiveBar, negativeBar] = column.columnGroups[0]?.bars ?? [];
    expect(positiveBar).toMatchObject({
      direction: "positive",
      leftRatio: 1 / 3,
      seriesName: "Profit",
      topRatio: 0,
    });
    expect(positiveBar?.heightRatio).toBeCloseTo(2 / 3);
    expect(positiveBar?.widthRatio).toBeCloseTo(2 / 3);
    expect(negativeBar).toMatchObject({
      direction: "negative",
      leftRatio: 0,
      seriesName: "Loss",
    });
    expect(negativeBar?.heightRatio).toBeCloseTo(1 / 3);
    expect(negativeBar?.topRatio).toBeCloseTo(2 / 3);
    expect(negativeBar?.widthRatio).toBeCloseTo(1 / 3);
    expect(column.columnGroups[0]?.bars).toMatchObject([
      {
        direction: "positive",
        leftRatio: 1 / 3,
        seriesName: "Profit",
        topRatio: 0,
      },
      {
        direction: "negative",
        leftRatio: 0,
        seriesName: "Loss",
      },
    ]);

    const line = createChartRenderViewModel({
      chart: { type: "line" },
      data: {
        categories: ["Jan", "Feb"],
        series: [{ name: "Profit", values: [-10, 20] }],
        source,
      },
      fallbackTitle: "Chart 1",
    });
    if (line.kind !== "line") {
      throw new Error("Expected line chart render model");
    }
    expect(line.lineSeries[0]?.segments).toEqual(["M 0 1 L 1 0"]);
  });

  it("supports negative-only and all-zero domains without positive-only scaling", () => {
    const negativeOnly = createChartRenderViewModel({
      chart: { type: "bar" },
      data: {
        categories: ["Jan"],
        series: [{ name: "Loss", values: [-10] }],
        source,
      },
      fallbackTitle: "Chart 1",
    });
    expect(negativeOnly).toMatchObject({
      valueAxis: {
        baselineRatio: 1,
        baselineXRatio: 1,
        baselineYRatio: 0,
        max: 0,
        min: -10,
        span: 10,
      },
    });
    expect(negativeOnly.kind === "bar" ? negativeOnly.barGroups[0]?.bars[0] : null).toMatchObject({
      direction: "negative",
      heightRatio: 1,
      leftRatio: 0,
      widthRatio: 1,
    });

    const allZero = createChartRenderViewModel({
      chart: { type: "line" },
      data: {
        categories: ["Jan", "Feb"],
        series: [{ name: "Baseline", values: [0, 0] }],
        source,
      },
      fallbackTitle: "Chart 1",
    });
    expect(allZero).toMatchObject({
      status: "ready",
      valueAxis: {
        baselineRatio: 0.5,
        baselineXRatio: 0.5,
        baselineYRatio: 0.5,
        max: 1,
        min: -1,
        span: 2,
      },
    });
    expect(allZero.kind === "line" ? allZero.lineSeries[0]?.segments : null).toEqual(["M 0 0.5 L 1 0.5"]);
  });

  it("returns an empty read model for unresolved or non-numeric data", () => {
    expect(createChartRenderViewModel({
      chart: undefined,
      data: null,
      fallbackTitle: "Chart 1",
    })).toMatchObject({
      emptyReason: "missingData",
      status: "empty",
      title: "Chart 1",
    });

    expect(createChartRenderViewModel({
      chart: { showLegend: true },
      data: {
        categories: ["Jan"],
        series: [
          { name: "Sales", values: [null] },
          { name: "Cost", values: [null] },
        ],
        source,
      },
      fallbackTitle: "Chart 1",
    })).toMatchObject({
      emptyReason: "missingValues",
      legendItems: [],
      status: "empty",
    });
  });

  it("normalizes chart spec and sanitizes invalid numeric values", () => {
    const model = createChartRenderViewModel({
      chart: {
        showLegend: false,
        title: "  ",
        type: "scatter",
      },
      data: {
        categories: ["Jan", "Feb"],
        series: [{
          name: "Sales",
          values: [Number.POSITIVE_INFINITY, -5],
        }],
        source,
      },
      fallbackTitle: "Fallback",
    });

    expect(model).toMatchObject({
      chartType: "scatter",
      kind: "scatter",
      legendItems: [],
      showLegend: false,
      status: "ready",
      title: "Fallback",
      valueAxis: {
        baselineRatio: 1,
        max: 0,
        min: -5,
      },
    });
    expect(model.series[0]?.values).toEqual([null, -5]);
  });

  it("applies blank-cell policies to rendered series and paths", () => {
    const data: ResolvedChartData = {
      categories: ["Jan", "Feb", "Mar"],
      series: [{ name: "Sales", values: [10, null, 30] }],
      source,
    };
    const connected = createChartRenderViewModel({
      chart: {
        dataOptions: { blankCellMode: "connect" },
        type: "line",
      },
      data,
      fallbackTitle: "Chart 1",
    });
    expect(connected).toMatchObject({
      blankCellMode: "connect",
      series: [{ values: [10, null, 30] }],
    });
    expect(connected.kind === "line" ? connected.lineSeries[0]?.segments : null)
      .toEqual(["M 0 0.6667 L 1 0"]);

    const zeroFilled = createChartRenderViewModel({
      chart: {
        dataOptions: { blankCellMode: "zero" },
      },
      data,
      fallbackTitle: "Chart 1",
    });
    expect(zeroFilled).toMatchObject({
      blankCellMode: "zero",
      series: [{ values: [10, 0, 30] }],
    });
    expect(zeroFilled.kind === "column"
      ? zeroFilled.columnGroups[1]?.bars[0]?.direction
      : null).toBe("zero");
  });

  it("uses resolved per-series X values for scatter charts", () => {
    const model = createChartRenderViewModel({
      chart: { type: "scatter" },
      data: {
        categories: ["A", "B"],
        series: [{
          axisGroup: "secondary",
          chartType: "scatter",
          name: "Sales",
          values: [10, 20],
          xValues: [100, 250],
        }],
        source,
      },
      fallbackTitle: "Chart 1",
    });

    expect(model.series[0]).toMatchObject({
      axisGroup: "secondary",
      chartType: "scatter",
      xValues: [100, 250],
    });
    expect(model.kind === "combo"
      ? model.scatterSeries[0]?.points.map((point) => point.xValue)
      : null).toEqual([100, 250]);
    expect(model.kind === "combo" ? model.secondaryXAxis?.max : null).toBe(250);
  });

  it("treats null and short explicit Scatter X values as gaps with resolved X labels", () => {
    const model = createChartRenderViewModel({
      chart: { type: "scatter" },
      data: {
        categories: ["A", "B", "C"],
        series: [{
          name: "Sales",
          values: [10, 20, 30],
          xValues: [100, null],
        }],
        source,
      },
      fallbackTitle: "Chart 1",
    });

    if (model.kind !== "scatter") throw new Error("Expected Scatter chart");
    expect(model.scatterSeries[0]?.points).toMatchObject([
      { value: 10, xLabel: "100", xValue: 100 },
      { value: null, xLabel: "", xValue: null },
      { value: null, xLabel: "", xValue: null },
    ]);
    expect(model.scatterSeries[0]?.segments).toEqual(["M 1 0"]);
  });

  it("keeps invalid explicit X positions as gaps on logarithmic combo Scatter axes", () => {
    const model = createChartRenderViewModel({
      chart: {
        axes: { secondaryCategory: { logarithmic: true } },
        series: [{ sourceIndex: 0 }, {
          axisGroup: "secondary",
          chartType: "scatter",
          sourceIndex: 1,
        }],
        type: "column",
      },
      data: {
        categories: ["A", "B", "C"],
        series: [{ name: "Bars", sourceIndex: 0, values: [1, 2, 3] }, {
          axisGroup: "secondary",
          chartType: "scatter",
          name: "Scatter",
          presentationIndex: 1,
          sourceIndex: 1,
          values: [10, 20, 30],
          xValues: [1, 0, 100],
        }],
        source,
      },
      fallbackTitle: "Chart 1",
    });

    if (model.kind !== "combo") throw new Error("Expected combo chart");
    expect(model.scatterSeries[0]?.points).toMatchObject([
      { value: 10, xLabel: "1", xValue: 1 },
      { value: null, xLabel: "0", xValue: 0 },
      { value: 30, xLabel: "100", xValue: 100 },
    ]);
    expect(model.scatterSeries[0]?.segments).toHaveLength(2);
  });

  it("preserves compressed category identity for visibility-projected Scatter points", () => {
    const model = createChartRenderViewModel({
      chart: { type: "scatter" },
      data: {
        categories: ["10", "30"],
        categoryIndexes: [0, 2],
        series: [{
          name: "Projected",
          pointIndexes: [0, 2],
          values: [10, 30],
        }],
        source,
      },
      fallbackTitle: "Chart 1",
    });

    if (model.kind !== "scatter") throw new Error("Expected Scatter chart");
    expect(model.scatterSeries[0]?.points).toMatchObject([
      { categoryName: "10", value: 10, xValue: 10 },
      { categoryName: "2", value: null, xValue: null },
      { categoryName: "30", value: 30, xValue: 30 },
    ]);

    const labeled = createChartRenderViewModel({
      chart: { type: "scatter" },
      data: {
        categories: ["A", "C"],
        categoryIndexes: [0, 2],
        series: [{
          name: "Projected",
          pointIndexes: [0, 2],
          values: [10, 30],
          xValues: [1, 3],
        }],
        source,
      },
      fallbackTitle: "Chart 2",
    });
    if (labeled.kind !== "scatter") throw new Error("Expected Scatter chart");
    expect(labeled.scatterSeries[0]?.points).toMatchObject([
      { categoryName: "A", value: 10, xValue: 1 },
      { categoryName: "2", value: null, xValue: null },
      { categoryName: "C", value: 30, xValue: 3 },
    ]);
  });

  it("excludes Scatter Y values whose explicit X cannot render from axis domains", () => {
    const scatter = createChartRenderViewModel({
      chart: { dataOptions: { blankCellMode: "zero" }, type: "scatter" },
      data: {
        categories: ["A", "B"],
        series: [{
          name: "Scatter",
          values: [10, 1_000_000],
          xValues: [1, null],
        }],
        source,
      },
      fallbackTitle: "Scatter",
    });
    expect(scatter.kind === "scatter" ? scatter.valueAxis.max : null).toBe(10);
    expect(scatter.kind === "scatter" ? scatter.scatterSeries[0]?.points[1] : null)
      .toMatchObject({ value: null, xValue: null });

    const combo = createChartRenderViewModel({
      chart: {
        axes: { secondaryCategory: { logarithmic: true } },
        dataOptions: { blankCellMode: "zero" },
        series: [{ sourceIndex: 0 }, {
          axisGroup: "secondary",
          chartType: "scatter",
          sourceIndex: 1,
        }],
        type: "column",
      },
      data: {
        categories: ["A", "B"],
        series: [{ name: "Bars", sourceIndex: 0, values: [1, 2] }, {
          axisGroup: "secondary",
          chartType: "scatter",
          name: "Scatter",
          presentationIndex: 1,
          sourceIndex: 1,
          values: [20, 999_999],
          xValues: [1, null],
        }],
        source,
      },
      fallbackTitle: "Combo",
    });
    if (combo.kind !== "combo") throw new Error("Expected combo chart");
    expect(combo.valueAxis.max).toBe(2);
    expect(combo.secondaryValueAxis?.max).toBe(20);
    expect(combo.scatterSeries[0]?.points[1]).toMatchObject({
      value: null,
      xValue: null,
    });
  });

  it("propagates title visibility and structured color fallbacks", () => {
    const model = createChartRenderViewModel({
      chart: {
        series: [{
          sourceIndex: 0,
          style: { line: { color: "#123456" } },
        }],
        showTitle: false,
        style: { palette: ["#abcdef"] },
      },
      data: {
        categories: ["Jan"],
        series: [
          { name: "Sales", values: [10] },
          { name: "Cost", values: [4] },
        ],
        source,
      },
      fallbackTitle: "Chart 1",
    });

    expect(model).toMatchObject({
      showTitle: false,
      title: "Chart 1",
    });
    expect(model.series.map((series) => series.color)).toEqual(["#123456", "#abcdef"]);
  });
});
