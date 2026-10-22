import type * as Core from "@msheet/core/types";
import type { AreaReference } from "./area-reference";

/** Single rectangles retain their compact document form. Split membership uses
 * areas exclusively; consumers must not substitute a bounding rectangle. */
export type ChartRangeReference =
  | (Core.ChartRangeReference & {readonly areas?: never})
  | (AreaReference & {readonly range?: never});
export type ChartDataSource = Exclude<Core.ChartDataSource, {kind: "range"}>
  | (ChartRangeReference & {kind: "range"; orientation: "rows" | "columns"; /** Retain numeric role-band interpretation independently of visual chart type. */ layout?: "bubble"});
export interface ChartSeriesSpec extends Omit<Core.ChartSeriesSpec, "sourceLine" | "valuesSource" | "xValuesSource" | "bubbleSizeSource"> {
  sourceLine?: ChartRangeReference;
  valuesSource?: ChartRangeReference;
  xValuesSource?: ChartRangeReference;
  bubbleSizeSource?: ChartRangeReference;
}
export interface ChartSheetObjectSpec extends Omit<Core.ChartSheetObjectSpec, "source" | "series" | "categorySource"> {
  source?: ChartDataSource;
  series?: ChartSeriesSpec[];
  categorySource?: ChartRangeReference;
}
export interface ChartSheetObject extends Omit<Core.ChartSheetObject, "chart"> {
  chart?: ChartSheetObjectSpec;
}
export type SheetObject = Exclude<Core.SheetObject, {kind: "chart"}> | ChartSheetObject;
