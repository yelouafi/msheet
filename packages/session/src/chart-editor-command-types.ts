import type {
  ChartAxesSpec,
  ChartSeriesSpec,
} from "@msheet/core/types";

export type ChartEditorAxisKey = keyof ChartAxesSpec;

export interface ChartEditorDisplayOptionsPatch {
  dataLabels?: boolean;
  showCategoryAxis?: boolean;
  showGridlines?: boolean;
  showTitle?: boolean;
  showValueAxis?: boolean;
}

export type ChartEditorSeriesRangeTarget =
  | "bubbleSizes"
  | "values"
  | "xValues";

export type ChartEditorSeriesNameInput =
  | { kind: "automatic" }
  | { kind: "cell"; source: NonNullable<ChartSeriesSpec["nameSource"]> }
  | { kind: "text"; text: string };
