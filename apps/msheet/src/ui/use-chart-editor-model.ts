import {
  useCallback,
  useMemo,
} from "react";
import type {
  ChartDataSource,
  ChartSheetObjectSpec,
  ChartSeriesStyle,
  ChartType,
  ChartSourceOrientation,
  ChartSeriesSpec,
  SelectionRange,
  SpreadsheetChartEditorReadModel,
  SpreadsheetChartSourceHighlightRange,
  SpreadsheetCustomColorCommand,
  SpreadsheetReferenceHighlightLineStyle,
  SpreadsheetReferenceHighlightSource,
  SpreadsheetSheetObjectCommand,
} from "./spreadsheet-ui-session";
import {
  getSpreadsheetSessionRuntimeBinding,
  subscribeSpreadsheetSessionRuntimeInvalidation,
} from "../store/spreadsheet-session-runtime-binding";
import {
  useFocusedExternalModel,
} from "./use-focused-external-model";

export interface ChartEditorActions {
  close: () => boolean;
  clearSourceHighlight: () => boolean;
  dispatchCommand: (command: SpreadsheetSheetObjectCommand) => boolean;
  formatSourceRange: (range: Pick<SelectionRange, "start" | "end">) => string;
  getCurrentSelection: () => ChartEditorSelectionSnapshot;
  parseSourceRangeText: (text: string) => SelectionRange | null;
  selectObject: (objectId: string | null) => boolean;
  rememberCustomColor: (color: string) => boolean;
  setDataConfiguration: (
    objectId: string,
    series: ChartSeriesSpec[],
    categoryRange: SelectionRange | undefined,
  ) => boolean;
  setCategoryColor: (objectId: string, categoryIndex: number, color: string | undefined) => boolean;
  setLegendVisible: (objectId: string, visible: boolean) => boolean;
  setSeriesColor: (objectId: string, seriesIndex: number, color: string | undefined) => boolean;
  setSeriesStyle: (
    objectId: string,
    seriesIndex: number,
    style: ChartSeriesStyle | undefined,
  ) => boolean;
  setSourceHighlight: (
    ranges: SpreadsheetChartSourceHighlightRange[],
    lineStyle: SpreadsheetReferenceHighlightLineStyle,
    suppressSelectionOverlay?: boolean,
  ) => boolean;
  setSourceOrientation: (objectId: string, orientation: ChartSourceOrientation) => boolean;
  setSourceRange: (objectId: string, range: SelectionRange) => boolean;
  setTitle: (objectId: string, title: string) => boolean;
  setType: (objectId: string, chartType: ChartType) => boolean;
  updateSource: (objectId: string, source: ChartDataSource | undefined) => boolean;
  updateSpec: (objectId: string, spec: ChartSheetObjectSpec) => boolean;
}

export interface ChartEditorModel {
  actions: ChartEditorActions;
  selection: ChartEditorSelectionSnapshot;
  viewModel: SpreadsheetChartEditorReadModel | null;
}

export interface ChartEditorSelectionSnapshot {
  activeSheetId: string;
  selectionRanges: SelectionRange[];
}

function getSession() {
  return getSpreadsheetSessionRuntimeBinding().session;
}

function createChartEditorReadModel(): SpreadsheetChartEditorReadModel | null {
  return getSession().sheetObjects.getChartEditorReadModel();
}

function createChartEditorSelectionSnapshot(): ChartEditorSelectionSnapshot {
  const state = getSession().getState();
  return {
    activeSheetId: state.activeSheetId,
    selectionRanges: state.selection.ranges,
  };
}

function createChartSourceHighlightSource(
  ranges: SpreadsheetChartSourceHighlightRange[],
  lineStyle: SpreadsheetReferenceHighlightLineStyle,
  suppressSelectionOverlay?: boolean,
): SpreadsheetReferenceHighlightSource {
  return {
    kind: "chartSource",
    lineStyle,
    ranges,
    suppressSelectionOverlay,
  };
}

function createRememberCustomColorCommand(color: string): SpreadsheetCustomColorCommand {
  return {
    kind: "rememberCustomColor",
    color,
  };
}

export function useChartEditorModel(): ChartEditorModel {
  const viewModel = useFocusedExternalModel(
    subscribeSpreadsheetSessionRuntimeInvalidation,
    createChartEditorReadModel,
  );
  const selection = useFocusedExternalModel(
    subscribeSpreadsheetSessionRuntimeInvalidation,
    createChartEditorSelectionSnapshot,
  );
  const dispatchCommand = useCallback(
    (command: SpreadsheetSheetObjectCommand) => getSession().sheetObjects.dispatchCommand(command),
    [],
  );
  const close = useCallback(
    () => dispatchCommand({ kind: "selectSheetObject", objectId: null }),
    [dispatchCommand],
  );
  const selectObject = useCallback(
    (objectId: string | null) => dispatchCommand({ kind: "selectSheetObject", objectId }),
    [dispatchCommand],
  );
  const rememberCustomColor = useCallback(
    (color: string) =>
      getSession().toolbar.dispatchCustomColorCommand(createRememberCustomColorCommand(color)),
    [],
  );
  const clearSourceHighlight = useCallback(
    () => getSession().referenceHighlights.dispatch({
      kind: "clearReferenceHighlightSource",
      sourceKind: "chartSource",
    }),
    [],
  );
  const formatSourceRange = useCallback(
    (range: Pick<SelectionRange, "start" | "end">) =>
      getSession().sheetObjects.formatChartSourceRange(range),
    [],
  );
  const getCurrentSelection = useCallback(
    () => createChartEditorSelectionSnapshot(),
    [],
  );
  const parseSourceRangeText = useCallback(
    (text: string) => getSession().sheetObjects.parseChartSourceRangeText(text),
    [],
  );
  const setTitle = useCallback(
    (objectId: string, title: string) => dispatchCommand({
      kind: "setChartTitle",
      objectId,
      title,
    }),
    [dispatchCommand],
  );
  const setType = useCallback(
    (objectId: string, chartType: ChartType) => dispatchCommand({
      kind: "setChartType",
      objectId,
      chartType,
    }),
    [dispatchCommand],
  );
  const setSeriesColor = useCallback(
    (objectId: string, seriesIndex: number, color: string | undefined) => dispatchCommand({
      kind: "setChartSeriesColor",
      objectId,
      seriesIndex,
      color,
    }),
    [dispatchCommand],
  );
  const setSeriesStyle = useCallback(
    (
      objectId: string,
      seriesIndex: number,
      style: ChartSeriesStyle | undefined,
    ) => dispatchCommand({
      kind: "setChartSeriesStyle",
      objectId,
      seriesIndex,
      style,
    }),
    [dispatchCommand],
  );
  const setCategoryColor = useCallback(
    (objectId: string, categoryIndex: number, color: string | undefined) => dispatchCommand({
      categoryIndex,
      color,
      kind: "setChartCategoryColor",
      objectId,
    }),
    [dispatchCommand],
  );
  const setDataConfiguration = useCallback(
    (
      objectId: string,
      series: ChartSeriesSpec[],
      categoryRange: SelectionRange | undefined,
    ) => dispatchCommand({
      categoryRange,
      kind: "setChartDataConfiguration",
      objectId,
      series,
    }),
    [dispatchCommand],
  );
  const setLegendVisible = useCallback(
    (objectId: string, visible: boolean) => dispatchCommand({
      kind: "setChartLegendVisible",
      objectId,
      visible,
    }),
    [dispatchCommand],
  );
  const setSourceHighlight = useCallback(
    (
      ranges: SpreadsheetChartSourceHighlightRange[],
      lineStyle: SpreadsheetReferenceHighlightLineStyle,
      suppressSelectionOverlay?: boolean,
    ) =>
      getSession().referenceHighlights.dispatch({
        kind: "setReferenceHighlightSource",
        source: createChartSourceHighlightSource(ranges, lineStyle, suppressSelectionOverlay),
      }),
    [],
  );
  const setSourceOrientation = useCallback(
    (objectId: string, orientation: ChartSourceOrientation) => dispatchCommand({
      kind: "setChartSourceOrientation",
      objectId,
      orientation,
    }),
    [dispatchCommand],
  );
  const setSourceRange = useCallback(
    (objectId: string, range: SelectionRange) => dispatchCommand({
      kind: "setChartSourceRange",
      objectId,
      range,
    }),
    [dispatchCommand],
  );
  const updateSource = useCallback(
    (objectId: string, source: ChartDataSource | undefined) => dispatchCommand({
      kind: "updateChartSource",
      objectId,
      source,
    }),
    [dispatchCommand],
  );
  const updateSpec = useCallback(
    (objectId: string, spec: ChartSheetObjectSpec) => dispatchCommand({
      kind: "updateChartSpec",
      objectId,
      spec,
    }),
    [dispatchCommand],
  );
  const actions = useMemo<ChartEditorActions>(() => ({
    clearSourceHighlight,
    close,
    dispatchCommand,
    formatSourceRange,
    getCurrentSelection,
    parseSourceRangeText,
    selectObject,
    rememberCustomColor,
    setCategoryColor,
    setDataConfiguration,
    setLegendVisible,
    setSeriesColor,
    setSeriesStyle,
    setSourceHighlight,
    setSourceOrientation,
    setSourceRange,
    setTitle,
    setType,
    updateSource,
    updateSpec,
  }), [
    clearSourceHighlight,
    close,
    dispatchCommand,
    formatSourceRange,
    getCurrentSelection,
    parseSourceRangeText,
    selectObject,
    rememberCustomColor,
    setCategoryColor,
    setDataConfiguration,
    setLegendVisible,
    setSeriesColor,
    setSeriesStyle,
    setSourceHighlight,
    setSourceOrientation,
    setSourceRange,
    setTitle,
    setType,
    updateSource,
    updateSpec,
  ]);

  return {
    actions,
    selection,
    viewModel,
  };
}
