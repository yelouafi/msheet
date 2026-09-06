import type { ChartAxisGroup, ChartType } from "@msheet/core/types";
import type { StoredValue } from "./value";
import type { Immutable } from "../internal/owned-data";

export interface PivotChartData {
  readonly pivotId: string;
  readonly sheetId: string;
  readonly sourceRevision: number;
  readonly resultRevision: number;
  readonly categories: readonly {readonly index: number; readonly key: string; readonly text: string}[];
  readonly series: readonly {
    readonly sourceIndex: number;
    readonly semanticKey: string;
    readonly name: string;
    readonly presentationIndex?: number;
    readonly axisGroup?: ChartAxisGroup;
    readonly chartType?: ChartType;
    readonly color?: string;
    readonly points: readonly {
      readonly index: number;
      readonly value: Immutable<StoredValue>;
      readonly numericValue: number | null;
      readonly cell: {readonly sheetId: string; readonly row: number; readonly col: number} | null;
    }[];
  }[];
}
