import { describe, expect, it } from "vitest";
import {
  getChartSeriesCapabilities,
  normalizeChartSeriesCombination,
} from "../chart-capabilities";

describe("chart capabilities", () => {
  it("describes compatible series types per chart family", () => {
    expect(getChartSeriesCapabilities("column")).toEqual({
      allowedAxisGroups: ["primary", "secondary"],
      compatibleChartTypes: ["column", "line", "area", "scatter"],
    });
    expect(getChartSeriesCapabilities("bar")).toEqual({
      allowedAxisGroups: ["primary", "secondary"],
      compatibleChartTypes: ["bar", "line"],
    });
    expect(getChartSeriesCapabilities("pie")).toEqual({
      allowedAxisGroups: ["primary"],
      compatibleChartTypes: ["pie"],
    });
    expect(getChartSeriesCapabilities("bubble")).toEqual({
      allowedAxisGroups: ["primary"],
      compatibleChartTypes: ["bubble"],
    });
  });

  it("keeps scatter overlays on the secondary axis", () => {
    expect(normalizeChartSeriesCombination("column", {
      chartType: "scatter",
      sourceIndex: 0,
    })).toEqual({
      axisGroup: "secondary",
      chartType: "scatter",
      sourceIndex: 0,
    });
  });

  it("drops unsupported overrides and invalid axis assignments", () => {
    expect(normalizeChartSeriesCombination("bar", {
      axisGroup: "secondary",
      chartType: "area",
      sourceIndex: 0,
    })).toEqual({
      axisGroup: "secondary",
      sourceIndex: 0,
    });
    expect(normalizeChartSeriesCombination("pie", {
      axisGroup: "secondary",
      sourceIndex: 0,
    })).toEqual({
      sourceIndex: 0,
    });
  });
});
