import type {
  ChartAxesSpec,
  ChartSeriesSpec,
} from "@msheet/core/types";
import type { SpreadsheetEngine } from "@msheet/workbook";

export type SpreadsheetChartAxisKey = keyof ChartAxesSpec;

export interface SpreadsheetChartDisplayOptionsPatch {
  dataLabels?: boolean;
  showCategoryAxis?: boolean;
  showGridlines?: boolean;
  showTitle?: boolean;
  showValueAxis?: boolean;
}

export type SpreadsheetChartSeriesRangeTarget =
  | "bubbleSizes"
  | "values"
  | "xValues";

export type SpreadsheetChartSeriesNameInput =
  | { kind: "automatic" }
  | { kind: "cell"; source: NonNullable<ChartSeriesSpec["nameSource"]> }
  | { kind: "text"; text: string };

export interface ChartEditorCommandContext {
  readonly engine: SpreadsheetEngine;
  setState(partial: {
    activeSheetId?: string;
    selectedSheetObjectId?: string | null;
  }): void;
  withDocumentHistoryResult<T>(
    action: () => T,
    shouldRecord?: (result: T) => boolean,
  ): T;
}
