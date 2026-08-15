import { describe, expect, it } from "vitest";
import {
  createGridHorizontalBarDataLabelPlacement,
  createGridPointDataLabelPlacement,
  createGridVerticalBarDataLabelPlacement,
} from "../chart-data-label-placement-view-model";

describe("chart data label placement view model", () => {
  it("places a positive vertical value outside its end", () => {
    expect(createGridVerticalBarDataLabelPlacement({
      direction: "positive",
      heightRatio: 0.4,
      topRatio: 0.2,
    }, "auto", 0.5)).toEqual({
      inside: false,
      offsetX: 0,
      offsetY: -2,
      translateXPercent: -50,
      translateYPercent: -100,
      xRatio: 0.5,
      yRatio: 0.2,
    });
  });

  it("keeps a negative horizontal inside-end label within the bar", () => {
    expect(createGridHorizontalBarDataLabelPlacement({
      direction: "negative",
      leftRatio: 0.1,
      widthRatio: 0.3,
    }, "insideEnd")).toMatchObject({
      inside: true,
      offsetX: 2,
      translateXPercent: 0,
      xRatio: 0.1,
      yRatio: 0.5,
    });
  });

  it("encodes point label anchors without DOM styles", () => {
    expect(createGridPointDataLabelPlacement(0.25, 0.75, "center"))
      .toMatchObject({
        inside: true,
        translateXPercent: -50,
        translateYPercent: -50,
        xRatio: 0.25,
        yRatio: 0.75,
      });
  });
});
