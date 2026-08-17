import {
  useCallback,
  useMemo,
} from "react";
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

function getChartEditorSelectionSnapshotKey(
  snapshot: ChartEditorSelectionSnapshot,
  active: boolean,
): string {
  return active ? JSON.stringify(snapshot) : "inactive";
}

export function useChartEditorSelectionSnapshot(
  active: boolean,
): ChartEditorSelectionSnapshot {
  const getSnapshotKey = useCallback(
    (snapshot: ChartEditorSelectionSnapshot) =>
      getChartEditorSelectionSnapshotKey(snapshot, active),
    [active],
  );
  return useFocusedExternalModel(
    subscribeSpreadsheetSessionRuntimeInvalidation,
    createChartEditorSelectionSnapshot,
    getSnapshotKey,
  );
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
  const dispatchCommand = useCallback(
    (command: SpreadsheetSheetObjectCommand) => getSession().sheetObjects.dispatchCommand(command),
    [],
  );
  const addSeries = useCallback(
    (
      objectId: string,
      valuesSource: ChartRangeReference,
      options: { color?: string; name?: string } = {},
    ) => dispatchCommand({
      color: options.color,
      kind: "addChartSeries",
      name: options.name,
      objectId,
      valuesSource,
    }),
    [dispatchCommand],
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
  const setSeriesAxisGroup = useCallback(
    (objectId: string, seriesIndex: number, axisGroup: ChartAxisGroup) => dispatchCommand({
      axisGroup,
      kind: "setChartSeriesAxisGroup",
      objectId,
      seriesIndex,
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
  const setSeriesType = useCallback(
    (objectId: string, seriesIndex: number, chartType: ChartType | undefined) => dispatchCommand({
      chartType,
      kind: "setChartSeriesType",
      objectId,
      seriesIndex,
    }),
    [dispatchCommand],
  );
  const setSeriesName = useCallback(
    (
      objectId: string,
      seriesIndex: number,
      input: SpreadsheetChartSeriesNameInput,
    ) => dispatchCommand({
      input,
      kind: "setChartSeriesName",
      objectId,
      seriesIndex,
    }),
    [dispatchCommand],
  );
  const setSeriesRange = useCallback(
    (
      objectId: string,
      seriesIndex: number,
      target: SpreadsheetChartSeriesRangeTarget,
      source: ChartRangeReference | undefined,
    ) => dispatchCommand({
      kind: "setChartSeriesRange",
      objectId,
      seriesIndex,
      source,
      target,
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
  const setCategorySource = useCallback(
    (objectId: string, source: ChartRangeReference | undefined) => dispatchCommand({
      kind: "setChartCategorySource",
      objectId,
      source,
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
    (objectId: string, range: SelectionRange, sheetId?: string) => dispatchCommand({
      kind: "setChartSourceRange",
      objectId,
      range,
      sheetId,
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
  const updateAxis = useCallback(
    (
      objectId: string,
      axis: SpreadsheetChartAxisKey,
      patch: Partial<ChartAxisSpec> | null,
    ) => dispatchCommand({
      axis,
      kind: "updateChartAxis",
      objectId,
      patch,
    }),
    [dispatchCommand],
  );
  const updateDataLabels = useCallback(
    (objectId: string, patch: Partial<ChartDataLabelsSpec>) => dispatchCommand({
      kind: "updateChartDataLabels",
      objectId,
      patch,
    }),
    [dispatchCommand],
  );
  const updateDataOptions = useCallback(
    (objectId: string, patch: Partial<ChartDataOptions>) => dispatchCommand({
      kind: "updateChartDataOptions",
      objectId,
      patch,
    }),
    [dispatchCommand],
  );
  const updateDisplayOptions = useCallback(
    (
      objectId: string,
      patch: SpreadsheetChartDisplayOptionsPatch,
    ) => dispatchCommand({
      kind: "updateChartDisplayOptions",
      objectId,
      patch,
    }),
    [dispatchCommand],
  );
  const updateLegend = useCallback(
    (objectId: string, patch: Partial<ChartLegendSpec>) => dispatchCommand({
      kind: "updateChartLegend",
      objectId,
      patch,
    }),
    [dispatchCommand],
  );
  const updateStyle = useCallback(
    (objectId: string, patch: Partial<ChartStyleSpec>) => dispatchCommand({
      kind: "updateChartStyle",
      objectId,
      patch,
    }),
    [dispatchCommand],
  );
  const moveSeries = useCallback(
    (objectId: string, seriesIndex: number, targetIndex: number) => dispatchCommand({
      kind: "moveChartSeries",
      objectId,
      seriesIndex,
      targetIndex,
    }),
    [dispatchCommand],
  );
  const removeSeries = useCallback(
    (objectId: string, seriesIndex: number) => dispatchCommand({
      kind: "removeChartSeries",
      objectId,
      seriesIndex,
    }),
    [dispatchCommand],
  );
  const actions = useMemo<ChartEditorActions>(() => ({
    addSeries,
    clearSourceHighlight,
    close,
    dispatchCommand,
    formatSourceRange,
    getCurrentSelection,
    moveSeries,
    parseSourceRangeText,
    selectObject,
    removeSeries,
    rememberCustomColor,
    setCategoryColor,
    setCategorySource,
    setLegendVisible,
    setSeriesAxisGroup,
    setSeriesColor,
    setSeriesName,
    setSeriesRange,
    setSeriesStyle,
    setSeriesType,
    setSourceHighlight,
    setSourceOrientation,
    setSourceRange,
    setTitle,
    setType,
    updateAxis,
    updateDataLabels,
    updateDataOptions,
    updateDisplayOptions,
    updateLegend,
    updateSource,
    updateStyle,
  }), [
    addSeries,
    clearSourceHighlight,
    close,
    dispatchCommand,
    formatSourceRange,
    getCurrentSelection,
    moveSeries,
    parseSourceRangeText,
    selectObject,
    removeSeries,
    rememberCustomColor,
    setCategoryColor,
    setCategorySource,
    setLegendVisible,
    setSeriesAxisGroup,
    setSeriesColor,
    setSeriesName,
    setSeriesRange,
    setSeriesStyle,
    setSeriesType,
    setSourceHighlight,
    setSourceOrientation,
    setSourceRange,
    setTitle,
    setType,
    updateAxis,
    updateDataLabels,
    updateDataOptions,
    updateDisplayOptions,
    updateLegend,
    updateSource,
    updateStyle,
  ]);

  return {
    actions,
    viewModel,
  };
}
