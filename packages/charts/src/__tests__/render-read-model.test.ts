import { describe, expect, it } from "vitest";
import type { ResolvedChartData } from "@msheet/core/types";
import { createChartRenderReadModel } from "../render-read-model";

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
    const model = createChartRenderReadModel({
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
      kind: "chart-render",
      showLegend: true,
      status: "ready",
      title: "Revenue",
      valueAxis: {
        baseline: 0,
        max: 20,
        min: 0,
        positiveSpan: 20,
      },
    });
    expect(model.legendItems).toEqual([
      { color: "#4285f4", name: "Sales", seriesIndex: 0 },
      { color: "#34a853", name: "Cost", seriesIndex: 1 },
    ]);
    expect(model.columnGroups[1]).toEqual({
      bars: [
        {
          categoryIndex: 1,
          categoryName: "Feb",
          color: "#4285f4",
          heightRatio: 1,
          seriesIndex: 0,
          seriesName: "Sales",
          value: 20,
        },
        {
          categoryIndex: 1,
          categoryName: "Feb",
          color: "#34a853",
          heightRatio: 0,
          seriesIndex: 1,
          seriesName: "Cost",
          value: null,
        },
      ],
      categoryIndex: 1,
      name: "Feb",
    });
  });

  it("returns an empty read model for unresolved or non-numeric data", () => {
    expect(createChartRenderReadModel({
      chart: undefined,
      data: null,
      fallbackTitle: "Chart 1",
    })).toMatchObject({
      emptyReason: "missingData",
      status: "empty",
      title: "Chart 1",
    });

    expect(createChartRenderReadModel({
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
    const model = createChartRenderReadModel({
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
      legendItems: [],
      showLegend: false,
      status: "ready",
      title: "Fallback",
      valueAxis: {
        max: 1,
        min: -5,
      },
    });
    expect(model.series[0]?.values).toEqual([null, -5]);
    expect(model.columnGroups[1]?.bars[0]?.heightRatio).toBe(0);
  });
});
