import type {
  ChartAxisGroup,
  ChartAxisSpec,
  ChartDataSource,
  ChartDataLabelsSpec,
  ChartDataOptions,
  ChartLegendSpec,
  ChartRangeReference,
  ChartSeriesStyle,
  ChartStyleSpec,
  ChartType,
  ChartSourceOrientation,
  SelectionRange,
  SpreadsheetChartEditorReadModel,
  SpreadsheetChartAxisKey,
  SpreadsheetChartDisplayOptionsPatch,
  SpreadsheetChartSeriesNameInput,
  SpreadsheetChartSeriesRangeTarget,
  SpreadsheetChartSourceHighlightRange,
  SpreadsheetReferenceHighlightLineStyle,
  SpreadsheetSheetObjectCommand,
} from "./spreadsheet-ui-session";

export interface ChartEditorActions {
  addSeries: (
    objectId: string,
    valuesSource: ChartRangeReference,
    options?: { color?: string; name?: string },
  ) => boolean;
  close: () => boolean;
  clearSourceHighlight: () => boolean;
  dispatchCommand: (command: SpreadsheetSheetObjectCommand) => boolean;
  formatSourceRange: (range: Pick<SelectionRange, "start" | "end">) => string;
  getCurrentSelection: () => ChartEditorSelectionSnapshot;
  parseSourceRangeText: (text: string) => SelectionRange | null;
  selectObject: (objectId: string | null) => boolean;
  rememberCustomColor: (color: string) => boolean;
  setCategoryColor: (objectId: string, categoryIndex: number, color: string | undefined) => boolean;
  setCategorySource: (
    objectId: string,
    source: ChartRangeReference | undefined,
  ) => boolean;
  setLegendVisible: (objectId: string, visible: boolean) => boolean;
  setSeriesColor: (objectId: string, seriesIndex: number, color: string | undefined) => boolean;
  setSeriesAxisGroup: (
    objectId: string,
    seriesIndex: number,
    axisGroup: ChartAxisGroup,
  ) => boolean;
  setSeriesStyle: (
    objectId: string,
    seriesIndex: number,
    style: ChartSeriesStyle | undefined,
  ) => boolean;
  setSeriesName: (
    objectId: string,
    seriesIndex: number,
    input: SpreadsheetChartSeriesNameInput,
  ) => boolean;
  setSeriesRange: (
    objectId: string,
    seriesIndex: number,
    target: SpreadsheetChartSeriesRangeTarget,
    source: ChartRangeReference | undefined,
  ) => boolean;
  setSeriesType: (
    objectId: string,
    seriesIndex: number,
    chartType: ChartType | undefined,
  ) => boolean;
  setSourceHighlight: (
    ranges: SpreadsheetChartSourceHighlightRange[],
    lineStyle: SpreadsheetReferenceHighlightLineStyle,
    suppressSelectionOverlay?: boolean,
  ) => boolean;
  setSourceOrientation: (objectId: string, orientation: ChartSourceOrientation) => boolean;
  setSourceRange: (objectId: string, range: SelectionRange, sheetId?: string) => boolean;
  setTitle: (objectId: string, title: string) => boolean;
  setType: (objectId: string, chartType: ChartType) => boolean;
  moveSeries: (objectId: string, seriesIndex: number, targetIndex: number) => boolean;
  removeSeries: (objectId: string, seriesIndex: number) => boolean;
  updateAxis: (
    objectId: string,
    axis: SpreadsheetChartAxisKey,
    patch: Partial<ChartAxisSpec> | null,
  ) => boolean;
  updateDataLabels: (objectId: string, patch: Partial<ChartDataLabelsSpec>) => boolean;
  updateDataOptions: (objectId: string, patch: Partial<ChartDataOptions>) => boolean;
  updateDisplayOptions: (
    objectId: string,
    patch: SpreadsheetChartDisplayOptionsPatch,
  ) => boolean;
  updateLegend: (objectId: string, patch: Partial<ChartLegendSpec>) => boolean;
  updateSource: (objectId: string, source: ChartDataSource | undefined) => boolean;
  updateStyle: (objectId: string, patch: Partial<ChartStyleSpec>) => boolean;
}

export interface ChartEditorModel {
  actions: ChartEditorActions;
  viewModel: SpreadsheetChartEditorReadModel | null;
}

export interface ChartEditorSelectionSnapshot {
  activeSheetId: string;
  selectionRanges: SelectionRange[];
}


export interface SpreadsheetSelectionSnapshot {
  ranges: SelectionRange[];
  sheetId: string;
}
