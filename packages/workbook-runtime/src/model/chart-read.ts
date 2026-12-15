import type { ChartAxisGroup, ChartType } from "@msheet/core/types";
import type { StoredValue } from "./value";
import type { Immutable } from "../internal/owned-data";
import type { ChartRangeReference } from "./chart";

export interface WorkbookChartCellReference {readonly sheetId: string; readonly row: number; readonly col: number}
export interface WorkbookChartSample {
  readonly value: Immutable<StoredValue>;
  readonly numericValue: number | null;
  /** Null denotes a semantic sample with no worksheet cell. */
  readonly cell: WorkbookChartCellReference | null;
}
export interface WorkbookChartCategory {
  readonly index: number;
  readonly text: string;
  readonly semanticKey?: string;
  readonly cell: WorkbookChartCellReference | null;
  /** Index of the chart's `categoryStyles` entry that styles this category. */
  readonly presentationIndex?: number;
  /** On Pie and Doughnut charts keyed by line: the line a new style for this category persists. */
  readonly sourceLine?: Immutable<ChartRangeReference>;
}
export interface WorkbookChartSeries {
  readonly name: string;
  readonly chartType: ChartType;
  readonly sourceIndex?: number;
  readonly presentationIndex?: number;
  readonly semanticKey?: string;
  readonly axisGroup?: ChartAxisGroup;
  readonly color?: string;
  readonly points: readonly {readonly index: number; readonly y: WorkbookChartSample;
    readonly x?: WorkbookChartSample; readonly bubbleSize?: WorkbookChartSample}[];
}
export interface WorkbookChartData {
  readonly kind: "ordinary" | "pivot";
  readonly chartType: ChartType;
  readonly categories: readonly WorkbookChartCategory[];
  readonly series: readonly WorkbookChartSeries[];
  readonly pivot?: {readonly id: string; readonly sourceRevision: number; readonly resultRevision: number};
}

/** Visible rendering or retained source inspection, without changing authored
 * visibility options. Both projections read the same immutable version. */
export type WorkbookChartProjection = "visible" | "unfiltered";
