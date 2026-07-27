import type { ChartDataLabelsSpec } from "@msheet/core/types";
import type { ChartValueDirection } from "@msheet/charts";

export type GridChartDataLabelPosition =
  NonNullable<ChartDataLabelsSpec["position"]>;

export interface GridChartDataLabelPlacementViewModel {
  inside: boolean;
  offsetX: number;
  offsetY: number;
  translateXPercent: number;
  translateYPercent: number;
  xRatio: number;
  yRatio: number;
}

export interface GridVerticalBarDataLabelInput {
  direction: ChartValueDirection;
  heightRatio: number;
  topRatio: number;
}

export interface GridHorizontalBarDataLabelInput {
  direction: ChartValueDirection;
  leftRatio: number;
  widthRatio: number;
}

export function createGridVerticalBarDataLabelPlacement(
  bar: GridVerticalBarDataLabelInput,
  position: GridChartDataLabelPosition,
  xRatio: number,
): GridChartDataLabelPlacementViewModel {
  const endRatio = bar.topRatio + bar.heightRatio;
  if (position === "center") {
    return createPlacement(
      xRatio,
      bar.topRatio + bar.heightRatio / 2,
      -50,
      -50,
      0,
      0,
      true,
    );
  }
  if (position === "insideBase") {
    return bar.direction === "negative"
      ? createPlacement(xRatio, bar.topRatio, -50, 0, 0, 2, true)
      : createPlacement(xRatio, endRatio, -50, -100, 0, -2, true);
  }
  if (position === "insideEnd") {
    return bar.direction === "negative"
      ? createPlacement(xRatio, endRatio, -50, -100, 0, -2, true)
      : createPlacement(xRatio, bar.topRatio, -50, 0, 0, 2, true);
  }
  return bar.direction === "negative"
    ? createPlacement(xRatio, endRatio, -50, 0, 0, 2, false)
    : createPlacement(xRatio, bar.topRatio, -50, -100, 0, -2, false);
}

export function createGridHorizontalBarDataLabelPlacement(
  bar: GridHorizontalBarDataLabelInput,
  position: GridChartDataLabelPosition,
  yRatio = 0.5,
): GridChartDataLabelPlacementViewModel {
  const endRatio = bar.leftRatio + bar.widthRatio;
  if (position === "center") {
    return createPlacement(
      bar.leftRatio + bar.widthRatio / 2,
      yRatio,
      -50,
      -50,
      0,
      0,
      true,
    );
  }
  if (position === "insideBase") {
    return bar.direction === "negative"
      ? createPlacement(endRatio, yRatio, -100, -50, -2, 0, true)
      : createPlacement(bar.leftRatio, yRatio, 0, -50, 2, 0, true);
  }
  if (position === "insideEnd") {
    return bar.direction === "negative"
      ? createPlacement(bar.leftRatio, yRatio, 0, -50, 2, 0, true)
      : createPlacement(endRatio, yRatio, -100, -50, -2, 0, true);
  }
  return bar.direction === "negative"
    ? createPlacement(bar.leftRatio, yRatio, -100, -50, -3, 0, false)
    : createPlacement(endRatio, yRatio, 0, -50, 3, 0, false);
}

export function createGridPointDataLabelPlacement(
  xRatio: number,
  yRatio: number,
  position: GridChartDataLabelPosition,
): GridChartDataLabelPlacementViewModel {
  const translateYPercent = position === "center"
    ? -50
    : position === "insideBase"
      ? 45
      : -145;
  return createPlacement(
    xRatio,
    yRatio,
    -50,
    translateYPercent,
    0,
    0,
    position === "center",
  );
}

export function isGridBarDataLabelInsidePosition(
  position: GridChartDataLabelPosition,
): boolean {
  return position === "center"
    || position === "insideBase"
    || position === "insideEnd";
}

export function isGridPointDataLabelInsidePosition(
  position: GridChartDataLabelPosition,
): boolean {
  return position === "center";
}

function createPlacement(
  xRatio: number,
  yRatio: number,
  translateXPercent: number,
  translateYPercent: number,
  offsetX: number,
  offsetY: number,
  inside: boolean,
): GridChartDataLabelPlacementViewModel {
  return {
    inside,
    offsetX,
    offsetY,
    translateXPercent,
    translateYPercent,
    xRatio,
    yRatio,
  };
}
