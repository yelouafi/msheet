import type {
  CellCoord,
  ChartAxesSpec,
  ChartAxisGroup,
  ChartAxisSpec,
  ChartDataSource,
  ChartDataLabelsSpec,
  ChartDataOptions,
  ChartLegendSpec,
  ChartRangeReference,
  ChartSeriesSpec,
  ChartSeriesStyle,
  ChartSheetObjectSpec,
  ChartSourceOrientation,
  ChartStyleSpec,
  ChartType,
  ResolvedChartData,
  ResolvedChartDataMapping,
  SelectionRange,
  SelectionState,
  SheetObject,
  SheetObjectAnchor,
} from "@msheet/core/types";
import {
  normalizeChartSeriesStyle,
  normalizeChartSpec,
} from "@msheet/core/charts";
import {
  DEFAULT_CHART_SERIES_COLORS,
  SUPPORTED_CHART_RENDER_TYPES,
  getChartSeriesCapabilities,
  getChartCategoryColor,
  getChartSeriesColor,
  normalizeChartSeriesCombination,
} from "@msheet/charts";
import { normalizeBounds } from "@msheet/core/bounds";
import { getSelectionBounds } from "@msheet/core/selection";
import type { FormulaRef } from "@msheet/formula-language";
import type { SheetObjectAnchorInput } from "@msheet/core/sheet-objects";
import { DISPLAY_FORMAT_PLAIN_TEXT } from "@msheet/formula/display-format";
import { formatCellValue } from "./cell-display";
import {
  cellsForCellRange,
  formatCellRange,
  parseCellRangeText,
} from "./conditional-format-ranges";
import { normalizeDocumentColor } from "@msheet/core/document-colors";
import type { SpreadsheetChartSourceHighlightRange } from "./reference-highlight-session";
import type { SessionKernel } from "./session-kernel";

export interface SheetObjectSessionState {
  activeSheetId: string;
  selection: SelectionState;
  selectedSheetObjectId: string | null;
}

export interface SheetObjectSessionStatePatch {
  activeSheetId?: string;
  editingCell?: CellCoord | null;
  editingSheetId?: string | null;
  editValue?: string;
  editCursorPos?: number;
  editorSelectionStart?: number;
  editorSelectionEnd?: number;
  formulaAutocompleteIndex?: number;
  formulaRefAnchor?: CellCoord | null;
  formulaRefCurrent?: CellCoord | null;
  formulaRefInsertPos?: number;
  formulaRefLength?: number;
  formulaRefSheetId?: string | null;
  formulaSignatureOptionIndex?: number;
  selectedSheetObjectId?: string | null;
}

export interface SheetObjectSessionContext
  extends SessionKernel<SheetObjectSessionState, SheetObjectSessionStatePatch> {
  resetEditingState(sheetId: string): SheetObjectSessionStatePatch;
}

export interface SpreadsheetSheetObjectReadModel {
  activeSheetId: string;
  chartDataByObjectId: Record<string, ResolvedChartData | null>;
  objects: readonly SheetObject[];
  selectedObjectId: string | null;
}

export interface SpreadsheetChartEditorSeriesReadModel {
  allowedAxisGroups: readonly ChartAxisGroup[];
  axisGroup: ChartAxisGroup;
  bubbleSizeRangeText: string;
  bubbleSizeSheetId: string;
  chartTypeOverride: ChartType | null;
  compatibleChartTypes: readonly ChartType[];
  color: string;
  index: number;
  name: string;
  nameMode: "cell" | "text";
  nameOverride?: string;
  nameRangeText: string;
  nameSheetId: string;
  nameSourceOverridden: boolean;
  sourceIndex: number | null;
  style?: ChartSeriesStyle;
  valuesRangeText: string;
  valuesSheetId: string;
  valuesSourceOverridden: boolean;
  xValuesRangeText: string;
  xValuesSheetId: string;
}

export interface SpreadsheetChartEditorCategoryReadModel {
  color: string;
  index: number;
  name: string;
}

export interface SpreadsheetChartEditorTableColumnOption {
  id: string;
  name: string;
}

export interface SpreadsheetChartEditorTableSourceOption {
  columns: readonly SpreadsheetChartEditorTableColumnOption[];
  id: string;
  name: string;
  sheetId: string;
  sheetName: string;
  showTotals: boolean;
}

export interface SpreadsheetChartEditorNamedRangeSourceOption {
  name: string;
  sheetId: string;
  sheetName: string;
}

export interface SpreadsheetChartEditorReadModel {
  activeSheetId: string;
  axes: ChartAxesSpec;
  categoryCount: number;
  // Per-category entries with effective slice colors; only populated for
  // circular (pie/doughnut) charts, where colors apply per category.
  categoryItems: readonly SpreadsheetChartEditorCategoryReadModel[];
  categoryRange: SelectionRange | null;
  categoryRangeText: string;
  chartType: ChartType;
  chartTypes: readonly ChartType[];
  customColors: string[];
  dataLabels: boolean;
  dataLabelOptions: ChartDataLabelsSpec;
  dataMapping: ResolvedChartDataMapping | null;
  dataOptions: ChartDataOptions;
  legend: ChartLegendSpec;
  namedRangeSourceOptions: readonly SpreadsheetChartEditorNamedRangeSourceOption[];
  objectId: string;
  series: readonly SpreadsheetChartEditorSeriesReadModel[];
  seriesColorPalette: readonly string[];
  seriesCount: number;
  showCategoryAxis: boolean;
  showGridlines: boolean;
  showLegend: boolean;
  showTitle: boolean;
  showValueAxis: boolean;
  sourceIncludeTotals: boolean;
  sourceKind: ChartDataSource["kind"] | null;
  sourceNamedRangeName: string | null;
  sourceRange: SelectionRange | null;
  sourceRangeText: string;
  sourceOrientation: ChartSourceOrientation | null;
  sourceSheetId: string | null;
  sourceTableColumnIds: readonly string[];
  sourceTableId: string | null;
  style: ChartStyleSpec;
  tableSourceOptions: readonly SpreadsheetChartEditorTableSourceOption[];
  title: string;
}

export type SpreadsheetChartAxisKey = keyof ChartAxesSpec;

export interface SpreadsheetChartDisplayOptionsPatch {
  dataLabels?: boolean;
  showCategoryAxis?: boolean;
  showGridlines?: boolean;
  showTitle?: boolean;
  showValueAxis?: boolean;
}

export type SpreadsheetChartSeriesRangeTarget = "bubbleSizes" | "values" | "xValues";

export type SpreadsheetChartSeriesNameInput =
  | { kind: "automatic" }
  | { kind: "cell"; source: NonNullable<ChartSeriesSpec["nameSource"]> }
  | { kind: "text"; text: string };

export type SpreadsheetSheetObjectCommand =
  | {
      anchor?: SheetObjectAnchorInput;
      kind: "createChartSheetObject";
    }
  | {
      anchor?: SheetObjectAnchorInput;
      kind: "createChartFromSelection";
    }
  | {
      kind: "updateChartSpec";
      objectId: string;
      spec: ChartSheetObjectSpec;
    }
  | {
      kind: "updateChartSource";
      objectId: string;
      source?: ChartDataSource;
    }
  | {
      kind: "setChartTitle";
      objectId: string;
      title: string;
    }
  | {
      kind: "setChartType";
      objectId: string;
      chartType: ChartType;
    }
  | {
      axis: SpreadsheetChartAxisKey;
      kind: "updateChartAxis";
      objectId: string;
      patch: Partial<ChartAxisSpec> | null;
    }
  | {
      kind: "updateChartDataLabels";
      objectId: string;
      patch: Partial<ChartDataLabelsSpec>;
    }
  | {
      kind: "updateChartDataOptions";
      objectId: string;
      patch: Partial<ChartDataOptions>;
    }
  | {
      kind: "updateChartDisplayOptions";
      objectId: string;
      patch: SpreadsheetChartDisplayOptionsPatch;
    }
  | {
      kind: "updateChartLegend";
      objectId: string;
      patch: Partial<ChartLegendSpec>;
    }
  | {
      kind: "updateChartStyle";
      objectId: string;
      patch: Partial<ChartStyleSpec>;
    }
  | {
      axisGroup: ChartAxisGroup;
      kind: "setChartSeriesAxisGroup";
      objectId: string;
      seriesIndex: number;
    }
  | {
      chartType?: ChartType;
      kind: "setChartSeriesType";
      objectId: string;
      seriesIndex: number;
    }
  | {
      color?: string;
      kind: "addChartSeries";
      name?: string;
      objectId: string;
      valuesSource: ChartRangeReference;
    }
  | {
      kind: "moveChartSeries";
      objectId: string;
      seriesIndex: number;
      targetIndex: number;
    }
  | {
      kind: "removeChartSeries";
      objectId: string;
      seriesIndex: number;
    }
  | {
      kind: "setChartCategorySource";
      objectId: string;
      source?: ChartRangeReference;
    }
  | {
      input: SpreadsheetChartSeriesNameInput;
      kind: "setChartSeriesName";
      objectId: string;
      seriesIndex: number;
    }
  | {
      kind: "setChartSeriesRange";
      objectId: string;
      seriesIndex: number;
      source?: ChartRangeReference;
      target: SpreadsheetChartSeriesRangeTarget;
    }
  | {
      color?: string;
      kind: "setChartSeriesColor";
      objectId: string;
      seriesIndex: number;
    }
  | {
      kind: "setChartSeriesStyle";
      objectId: string;
      seriesIndex: number;
      style?: ChartSeriesStyle;
    }
  | {
      categoryIndex: number;
      color?: string;
      kind: "setChartCategoryColor";
      objectId: string;
    }
  | {
      categoryRange?: SelectionRange;
      kind: "setChartDataConfiguration";
      objectId: string;
      series: ChartSeriesSpec[];
    }
  | {
      kind: "setChartLegendVisible";
      objectId: string;
      visible: boolean;
    }
  | {
      kind: "setChartSourceOrientation";
      objectId: string;
      orientation: ChartSourceOrientation;
    }
  | {
      kind: "setChartSourceRange";
      objectId: string;
      range: SelectionRange;
    }
  | {
      kind: "selectSheetObject";
      objectId: string | null;
    }
  | {
      anchor: SheetObjectAnchor | SheetObjectAnchorInput;
      kind: "updateSheetObjectAnchor";
      objectId: string;
    }
  | {
      deltaX: number;
      deltaY: number;
      kind: "moveSheetObject";
      objectId: string;
    }
  | {
      height: number;
      kind: "resizeSheetObject";
      objectId: string;
      width: number;
    }
  | {
      kind: "duplicateSheetObject";
      objectId: string;
    }
  | {
      kind: "deleteSheetObject";
      objectId: string;
    };

export interface SpreadsheetSheetObjectSessionApi {
  createChartFromSelection(anchor?: SheetObjectAnchorInput): SheetObject | null;
  createChartObject(anchor?: SheetObjectAnchorInput): SheetObject | null;
  deleteObject(objectId: string): boolean;
  dispatchCommand(command: unknown): boolean;
  duplicateObject(objectId: string): SheetObject | null;
  formatChartValue(value: number, displayFormat: string): string;
  formatChartSourceRange(range: Pick<SelectionRange, "start" | "end">): string;
  getChartSourceHighlightRefs(
    ranges: readonly SpreadsheetChartSourceHighlightRange[],
  ): FormulaRef[];
  getChartEditorReadModel(): SpreadsheetChartEditorReadModel | null;
  getChartValueDisplayFormat(objectId: string): string | null;
  getReadModel(): SpreadsheetSheetObjectReadModel;
  parseChartSourceRangeText(text: string): SelectionRange | null;
  setChartType(objectId: string, chartType: ChartType): SheetObject | null;
  updateChartAxis(
    objectId: string,
    axis: SpreadsheetChartAxisKey,
    patch: Partial<ChartAxisSpec> | null,
  ): SheetObject | null;
  updateChartDataLabels(
    objectId: string,
    patch: Partial<ChartDataLabelsSpec>,
  ): SheetObject | null;
  updateChartDataOptions(
    objectId: string,
    patch: Partial<ChartDataOptions>,
  ): SheetObject | null;
  updateChartDisplayOptions(
    objectId: string,
    patch: SpreadsheetChartDisplayOptionsPatch,
  ): SheetObject | null;
  updateChartLegend(
    objectId: string,
    patch: Partial<ChartLegendSpec>,
  ): SheetObject | null;
  updateChartStyle(
    objectId: string,
    patch: Partial<ChartStyleSpec>,
  ): SheetObject | null;
  setChartSeriesAxisGroup(
    objectId: string,
    seriesIndex: number,
    axisGroup: ChartAxisGroup,
  ): SheetObject | null;
  setChartSeriesType(
    objectId: string,
    seriesIndex: number,
    chartType: ChartType | undefined,
  ): SheetObject | null;
  addChartSeries(
    objectId: string,
    valuesSource: ChartRangeReference,
    options?: { color?: string; name?: string },
  ): SheetObject | null;
  moveChartSeries(
    objectId: string,
    seriesIndex: number,
    targetIndex: number,
  ): SheetObject | null;
  removeChartSeries(objectId: string, seriesIndex: number): SheetObject | null;
  setChartCategorySource(
    objectId: string,
    source: ChartRangeReference | undefined,
  ): SheetObject | null;
  setChartSeriesName(
    objectId: string,
    seriesIndex: number,
    input: SpreadsheetChartSeriesNameInput,
  ): SheetObject | null;
  setChartSeriesRange(
    objectId: string,
    seriesIndex: number,
    target: SpreadsheetChartSeriesRangeTarget,
    source: ChartRangeReference | undefined,
  ): SheetObject | null;
  setChartDataConfiguration(
    objectId: string,
    series: readonly ChartSeriesSpec[],
    categoryRange: SelectionRange | undefined,
  ): SheetObject | null;
  setChartSeriesColor(objectId: string, seriesIndex: number, color: string | undefined): SheetObject | null;
  setChartSeriesStyle(objectId: string, seriesIndex: number, style: ChartSeriesStyle | undefined): SheetObject | null;
  setChartCategoryColor(objectId: string, categoryIndex: number, color: string | undefined): SheetObject | null;
  setChartLegendVisible(objectId: string, visible: boolean): SheetObject | null;
  setChartSourceRange(objectId: string, range: SelectionRange): SheetObject | null;
  setChartSourceOrientation(objectId: string, orientation: ChartSourceOrientation): SheetObject | null;
  setChartTitle(objectId: string, title: string): SheetObject | null;
  moveObject(objectId: string, deltaX: number, deltaY: number): SheetObject | null;
  resizeObject(objectId: string, width: number, height: number): SheetObject | null;
  selectObject(objectId: string | null): boolean;
  updateChartSource(objectId: string, source: ChartDataSource | undefined): SheetObject | null;
  updateChartSpec(objectId: string, spec: ChartSheetObjectSpec): SheetObject | null;
  updateObjectAnchor(
    objectId: string,
    anchor: SheetObjectAnchor | SheetObjectAnchorInput,
  ): SheetObject | null;
}

export class SheetObjectSessionFacet implements SpreadsheetSheetObjectSessionApi {
  constructor(private readonly context: SheetObjectSessionContext) {}

  getReadModel(): SpreadsheetSheetObjectReadModel {
    const state = this.context.getState();
    const objects = this.context.engine.getSheetObjects(state.activeSheetId);
    const chartDataByObjectId: Record<string, ResolvedChartData | null> = {};
    for (const object of objects) {
      if (object.kind !== "chart") {
        chartDataByObjectId[object.id] = null;
        continue;
      }

      chartDataByObjectId[object.id] = this.context.engine.getResolvedChartData(object.id);
    }

    return {
      activeSheetId: state.activeSheetId,
      chartDataByObjectId,
      objects,
      selectedObjectId: state.selectedSheetObjectId,
    };
  }

  getChartEditorReadModel(): SpreadsheetChartEditorReadModel | null {
    const state = this.context.getState();
    if (!state.selectedSheetObjectId) return null;

    const object = this.context.engine.getSheetObject(state.selectedSheetObjectId);
    if (!object || object.kind !== "chart" || object.sheetId !== state.activeSheetId) return null;

    const chartSpec = normalizeChartSpec(object.chart);
    const chartData = this.context.engine.getResolvedChartData(object.id);
    const source = chartSpec.source?.kind === "range"
      ? chartSpec.source
      : null;
    const sourceRange = source
      ? normalizeSelectionRange(source.range)
      : null;
    const sourceSheetId = this.getChartSourceSheetId(chartSpec.source, object.sheetId);
    const categoryRange = chartSpec.categorySource
      ? normalizeSelectionRange(chartSpec.categorySource.range)
      : null;
    const chartType = chartSpec.type ?? "column";
    const tableSourceOptions = Object.values(this.context.engine.getTables())
      .flatMap((table): SpreadsheetChartEditorTableSourceOption[] => {
        const sheet = this.context.engine.getSheet(table.sheetId);
        if (!sheet) return [];
        return [{
          columns: [...table.columns]
            .sort((left, right) => left.index - right.index)
            .map((column) => ({ id: column.id, name: column.name })),
          id: table.id,
          name: table.name,
          sheetId: table.sheetId,
          sheetName: sheet.name,
          showTotals: table.showTotals ?? false,
        }];
      })
      .sort((left, right) => left.name.localeCompare(right.name));
    const namedRangeSourceOptions = Object.values(this.context.engine.getNamedRanges())
      .flatMap((namedRange): SpreadsheetChartEditorNamedRangeSourceOption[] => {
        const sheet = this.context.engine.getSheet(namedRange.sheetId);
        if (!sheet) return [];
        return [{
          name: namedRange.name,
          sheetId: namedRange.sheetId,
          sheetName: sheet.name,
        }];
      })
      .sort((left, right) => left.name.localeCompare(right.name));
    const tableSource = chartSpec.source?.kind === "table" ? chartSpec.source : null;
    const tableSourceOption = tableSource
      ? tableSourceOptions.find((option) => option.id === tableSource.tableId)
      : undefined;
    return {
      activeSheetId: state.activeSheetId,
      axes: chartSpec.axes ?? {},
      categoryCount: chartData?.categories.length ?? 0,
      categoryItems: chartType === "pie" || chartType === "doughnut"
          ? (chartData?.categories ?? []).map((name, index) => ({
            color: getChartCategoryColor(
              chartSpec.categoryStyles,
              index,
              chartSpec.style?.palette,
            ),
            index,
            name,
          }))
        : [],
      categoryRange,
      categoryRangeText: categoryRange ? this.formatChartSourceRange(categoryRange) : "",
      chartType,
      chartTypes: SUPPORTED_CHART_RENDER_TYPES,
      customColors: this.context.engine.getCustomColors(),
      dataLabels: chartSpec.dataLabels ?? false,
      dataLabelOptions: chartSpec.dataLabelOptions ?? {},
      dataMapping: chartData?.mapping ?? null,
      dataOptions: chartSpec.dataOptions ?? {},
      legend: chartSpec.legend ?? {},
      namedRangeSourceOptions,
      objectId: object.id,
      series: (chartData?.series ?? []).map((resolvedSeries, index) => {
        const spec = chartSpec.series?.[index];
        const sourceIndex = resolvedSeries?.sourceIndex ?? null;
        const nameOverride = spec?.name;
        const inferredNameCell = !nameOverride ? resolvedSeries?.label?.cell : undefined;
        const nameSource = spec?.nameSource ?? (inferredNameCell
          ? {
              cell: inferredNameCell,
              sheetId: sourceSheetId,
            }
          : undefined);
        const valueCells = resolvedSeries?.valueCells ?? [];
        const valuesRange = valueCells.length > 0
          ? normalizeSelectionRange({
              start: valueCells[0]!,
              end: valueCells[valueCells.length - 1]!,
            })
          : null;
        const combination = normalizeChartSeriesCombination(chartType, {
          ...spec,
          ...(resolvedSeries.chartType
            ? { chartType: resolvedSeries.chartType }
            : {}),
          sourceIndex: spec?.sourceIndex ?? resolvedSeries.sourceIndex ?? index,
        });
        const capabilities = getChartSeriesCapabilities(
          chartType,
          combination.chartType,
        );
        return {
          allowedAxisGroups: capabilities.allowedAxisGroups,
          axisGroup: combination.axisGroup ?? "primary",
          bubbleSizeRangeText: spec?.bubbleSizeSource
            ? this.formatChartSourceRange(spec.bubbleSizeSource.range)
            : "",
          bubbleSizeSheetId: spec?.bubbleSizeSource?.sheetId ?? sourceSheetId,
          chartTypeOverride: combination.chartType ?? null,
          compatibleChartTypes: capabilities.compatibleChartTypes,
          color: getChartSeriesColor(chartSpec, resolvedSeries, index),
          index,
          name: resolvedSeries.name,
          nameMode: nameSource ? "cell" : "text",
          ...(nameOverride ? { nameOverride } : {}),
          nameRangeText: nameSource
            ? this.formatChartSourceRange({ start: nameSource.cell, end: nameSource.cell })
            : "",
          nameSheetId: nameSource?.sheetId ?? sourceSheetId,
          nameSourceOverridden: Boolean(spec?.nameSource),
          sourceIndex,
          ...(spec?.style ? { style: spec.style } : {}),
          valuesRangeText: valuesRange ? this.formatChartSourceRange(valuesRange) : "",
          valuesSheetId: spec?.valuesSource?.sheetId ?? sourceSheetId,
          valuesSourceOverridden: Boolean(spec?.valuesSource),
          xValuesRangeText: spec?.xValuesSource
            ? this.formatChartSourceRange(spec.xValuesSource.range)
            : "",
          xValuesSheetId: spec?.xValuesSource?.sheetId ?? sourceSheetId,
        };
      }),
      seriesColorPalette: DEFAULT_CHART_SERIES_COLORS,
      seriesCount: chartData?.series.length ?? 0,
      showCategoryAxis: chartSpec.showCategoryAxis ?? true,
      showGridlines: chartSpec.showGridlines ?? true,
      showLegend: chartSpec.showLegend ?? true,
      showTitle: chartSpec.showTitle ?? true,
      showValueAxis: chartSpec.showValueAxis ?? true,
      sourceIncludeTotals: tableSource?.includeTotals ?? false,
      sourceKind: chartSpec.source?.kind ?? null,
      sourceNamedRangeName: chartSpec.source?.kind === "namedRange"
        ? chartSpec.source.name
        : null,
      sourceRange,
      sourceRangeText: sourceRange ? this.formatChartSourceRange(sourceRange) : "",
      sourceOrientation: chartSpec.source?.orientation ?? null,
      sourceSheetId: chartSpec.source ? sourceSheetId : null,
      sourceTableColumnIds: tableSource
        ? tableSource.columnIds ?? tableSourceOption?.columns.map((column) => column.id) ?? []
        : [],
      sourceTableId: tableSource?.tableId ?? null,
      style: chartSpec.style ?? {},
      tableSourceOptions,
      title: chartSpec.title ?? object.name,
    };
  }

  formatChartSourceRange(range: Pick<SelectionRange, "start" | "end">): string {
    return formatCellRange(range);
  }

  getChartValueDisplayFormat(objectId: string): string | null {
    const object = this.context.engine.getSheetObject(objectId);
    if (!object || object.kind !== "chart") return null;
    return this.getChartValueDisplayFormatForData(
      object,
      this.context.engine.getResolvedChartData(objectId),
    );
  }

  /**
   * Charts inherit their number formatting from the first value cell that
   * carries a display format, mirroring how spreadsheet apps format axes.
   */
  private getChartValueDisplayFormatForData(
    object: { chart?: ChartSheetObjectSpec; sheetId: string },
    data: ResolvedChartData | null,
  ): string | null {
    if (!data) return null;
    const sourceSheetId = this.getChartSourceSheetId(object.chart?.source, object.sheetId);
    for (const [index, series] of data.series.entries()) {
      const sheetId = object.chart?.series?.[index]?.valuesSource?.sheetId ?? sourceSheetId;
      for (const cell of series.valueCells ?? []) {
        const displayFormat = this.context.engine
          .getCellData(sheetId, cell.row, cell.col)?.format?.displayFormat;
        if (displayFormat && displayFormat !== DISPLAY_FORMAT_PLAIN_TEXT) {
          return displayFormat;
        }
      }
    }
    return null;
  }

  private getChartSourceSheetId(
    source: ChartDataSource | undefined,
    fallbackSheetId: string,
  ): string {
    switch (source?.kind) {
      case "range":
        return source.sheetId;
      case "table":
        return this.context.engine.getTable(source.tableId)?.sheetId ?? fallbackSheetId;
      case "namedRange":
        return this.context.engine.getNamedRange(source.name)?.sheetId ?? fallbackSheetId;
      default:
        return fallbackSheetId;
    }
  }

  formatChartValue(value: number, displayFormat: string): string {
    const settings = this.context.engine.getSettings();
    return formatCellValue(
      {
        format: { displayFormat },
        input: "",
        value: { kind: "number", value },
      },
      settings.locale,
      settings.dateOrderPreference,
      settings.decimalSeparator,
      settings.thousandsSeparator,
      settings.functionLanguage,
    );
  }

  parseChartSourceRangeText(text: string): SelectionRange | null {
    const range = parseCellRangeText(text, this.context.engine.getState().config);
    return range ? normalizeSelectionRange(range) : null;
  }

  getChartSourceHighlightRefs(
    ranges: readonly SpreadsheetChartSourceHighlightRange[],
  ): FormulaRef[] {
    return ranges.flatMap((entry) => {
      const sheet = this.context.engine.getSheet(entry.sheetId);
      if (!sheet) return [];

      const normalizedRange = normalizeSelectionRange(entry.range);
      return [{
        cells: cellsForCellRange(normalizedRange),
        color: entry.color ?? "#1a73e8",
        end: 0,
        label: this.formatChartSourceRange(normalizedRange),
        sheet: sheet.name,
        start: 0,
      }];
    });
  }

  createChartObject(anchor?: SheetObjectAnchorInput): SheetObject | null {
    const state = this.context.getState();
    const safeAnchor = anchor ?? {
      cell: { ...state.selection.activeCell },
      offsetX: 12,
      offsetY: 12,
    };
    const object = this.context.withDocumentHistoryResult(
      () => this.context.engine.createChartSheetObject(state.activeSheetId, {
        anchor: safeAnchor,
      }),
      (result) => result !== null,
    );
    if (!object) return null;

    this.context.setState({
      ...this.context.resetEditingState(object.sheetId),
      selectedSheetObjectId: object.id,
    });
    return object;
  }

  createChartFromSelection(anchor?: SheetObjectAnchorInput): SheetObject | null {
    const state = this.context.getState();
    if (state.selection.ranges.length !== 1) return null;

    let bounds = getSelectionBounds(state.selection);
    if (boundsAreSingleCell(bounds)) {
      // A single-cell selection charts the contiguous data region around it.
      bounds = this.context.engine.getCurrentRegion(state.activeSheetId, bounds.topLeft)
        ?? bounds;
    }
    const gridCols = this.context.engine.getState().config.cols;
    const safeAnchor = anchor ?? {
      cell: {
        row: bounds.topLeft.row,
        col: Math.min(Math.max(0, gridCols - 1), bounds.bottomRight.col + 1),
      },
      offsetX: 16,
      offsetY: 12,
    };
    const object = this.context.withDocumentHistoryResult(
      () => this.context.engine.createChartSheetObject(state.activeSheetId, {
        anchor: safeAnchor,
        // Without a usable region the chart starts sourceless; the editor
        // panel prompts for the data range.
        chart: boundsAreSingleCell(bounds)
          ? { type: "column" }
          : {
              source: {
                kind: "range",
                sheetId: state.activeSheetId,
                range: {
                  start: { ...bounds.topLeft },
                  end: { ...bounds.bottomRight },
                },
                orientation: getDefaultChartOrientation(bounds),
              },
              type: "column",
            },
      }),
      (result) => result !== null,
    );
    if (!object) return null;

    this.context.setState({
      ...this.context.resetEditingState(object.sheetId),
      selectedSheetObjectId: object.id,
    });
    return object;
  }

  selectObject(objectId: string | null): boolean {
    if (objectId === null) {
      if (this.context.getState().selectedSheetObjectId === null) return false;
      this.context.setState({ selectedSheetObjectId: null });
      return true;
    }

    const object = this.context.engine.getSheetObject(objectId);
    if (!object) return false;

    this.context.setState({
      ...this.context.resetEditingState(object.sheetId),
      selectedSheetObjectId: object.id,
    });
    return true;
  }

  updateObjectAnchor(
    objectId: string,
    anchor: SheetObjectAnchor | SheetObjectAnchorInput,
  ): SheetObject | null {
    const object = this.context.withDocumentHistoryResult(
      () => this.context.engine.updateSheetObjectAnchor(objectId, anchor),
      (result) => result !== null,
    );
    if (!object) return null;
    this.context.setState({
      activeSheetId: object.sheetId,
      selectedSheetObjectId: object.id,
    });
    return object;
  }

  moveObject(objectId: string, deltaX: number, deltaY: number): SheetObject | null {
    const object = this.context.engine.getSheetObject(objectId);
    if (!object) return null;
    return this.updateObjectAnchor(objectId, {
      ...object.anchor,
      offsetX: object.anchor.offsetX + deltaX,
      offsetY: object.anchor.offsetY + deltaY,
    });
  }

  resizeObject(objectId: string, width: number, height: number): SheetObject | null {
    const object = this.context.engine.getSheetObject(objectId);
    if (!object) return null;
    return this.updateObjectAnchor(objectId, {
      ...object.anchor,
      width,
      height,
    });
  }

  updateChartSpec(objectId: string, spec: ChartSheetObjectSpec): SheetObject | null {
    const object = this.context.withDocumentHistoryResult(
      () => this.context.engine.updateChartSpec(objectId, spec),
      (result) => result !== null,
    );
    if (!object) return null;
    this.context.setState({
      activeSheetId: object.sheetId,
      selectedSheetObjectId: object.id,
    });
    return object;
  }

  updateChartSource(objectId: string, source: ChartDataSource | undefined): SheetObject | null {
    const object = this.context.withDocumentHistoryResult(
      () => this.context.engine.updateChartSpec(objectId, {
        categorySource: undefined,
        series: undefined,
        seriesStyles: undefined,
        source,
      }),
      (result) => result !== null,
    );
    if (!object) return null;
    this.context.setState({
      activeSheetId: object.sheetId,
      selectedSheetObjectId: object.id,
    });
    return object;
  }

  setChartTitle(objectId: string, title: string): SheetObject | null {
    return this.updateChartSpec(objectId, { title });
  }

  setChartType(objectId: string, chartType: ChartType): SheetObject | null {
    const object = this.context.engine.getSheetObject(objectId);
    if (!object || object.kind !== "chart") return null;
    return this.updateChartSpec(objectId, {
      series: object.chart?.series?.map((series) => (
        normalizeChartSeriesCombination(chartType, series)
      )),
      type: chartType,
    });
  }

  updateChartAxis(
    objectId: string,
    axis: SpreadsheetChartAxisKey,
    patch: Partial<ChartAxisSpec> | null,
  ): SheetObject | null {
    const object = this.context.engine.getSheetObject(objectId);
    if (!object || object.kind !== "chart") return null;
    const axes = normalizeChartSpec(object.chart).axes ?? {};
    return this.updateChartSpec(objectId, {
      axes: {
        ...axes,
        [axis]: patch === null
          ? undefined
          : {
              ...axes[axis],
              ...patch,
            },
      },
    });
  }

  updateChartDataLabels(
    objectId: string,
    patch: Partial<ChartDataLabelsSpec>,
  ): SheetObject | null {
    const object = this.context.engine.getSheetObject(objectId);
    if (!object || object.kind !== "chart") return null;
    const spec = normalizeChartSpec(object.chart);
    return this.updateChartSpec(objectId, {
      dataLabelOptions: {
        ...spec.dataLabelOptions,
        ...patch,
      },
    });
  }

  updateChartDataOptions(
    objectId: string,
    patch: Partial<ChartDataOptions>,
  ): SheetObject | null {
    const object = this.context.engine.getSheetObject(objectId);
    if (!object || object.kind !== "chart") return null;
    const spec = normalizeChartSpec(object.chart);
    return this.updateChartSpec(objectId, {
      dataOptions: {
        ...spec.dataOptions,
        ...patch,
      },
    });
  }

  updateChartDisplayOptions(
    objectId: string,
    patch: SpreadsheetChartDisplayOptionsPatch,
  ): SheetObject | null {
    return this.updateChartSpec(objectId, patch);
  }

  updateChartLegend(
    objectId: string,
    patch: Partial<ChartLegendSpec>,
  ): SheetObject | null {
    const object = this.context.engine.getSheetObject(objectId);
    if (!object || object.kind !== "chart") return null;
    const spec = normalizeChartSpec(object.chart);
    return this.updateChartSpec(objectId, {
      legend: {
        ...spec.legend,
        ...patch,
      },
    });
  }

  updateChartStyle(
    objectId: string,
    patch: Partial<ChartStyleSpec>,
  ): SheetObject | null {
    const object = this.context.engine.getSheetObject(objectId);
    if (!object || object.kind !== "chart") return null;
    const spec = normalizeChartSpec(object.chart);
    return this.updateChartSpec(objectId, {
      style: {
        ...spec.style,
        ...patch,
      },
    });
  }

  setChartSeriesAxisGroup(
    objectId: string,
    seriesIndex: number,
    axisGroup: ChartAxisGroup,
  ): SheetObject | null {
    return this.updateChartSeriesSpec(objectId, seriesIndex, (series) => ({
      ...series,
      axisGroup,
    }));
  }

  setChartSeriesType(
    objectId: string,
    seriesIndex: number,
    chartType: ChartType | undefined,
  ): SheetObject | null {
    return this.updateChartSeriesSpec(objectId, seriesIndex, (series) => {
      const next = { ...series };
      if (chartType) {
        next.chartType = chartType;
      } else {
        delete next.chartType;
      }
      return next;
    });
  }

  private updateChartSeriesSpec(
    objectId: string,
    seriesIndex: number,
    update: (series: ChartSeriesSpec) => ChartSeriesSpec,
  ): SheetObject | null {
    if (!Number.isInteger(seriesIndex) || seriesIndex < 0) return null;
    const object = this.context.engine.getSheetObject(objectId);
    if (!object || object.kind !== "chart") return null;
    const chartData = this.context.engine.getResolvedChartData(objectId);
    if (!chartData?.series[seriesIndex]) return null;
    const series = this.createEditableSeriesSpecs(object, chartData);
    const current = series[seriesIndex];
    if (!current) return null;
    series[seriesIndex] = normalizeChartSeriesCombination(
      object.chart?.type ?? "column",
      update(current),
    );
    return this.updateChartSpec(objectId, {
      series,
      seriesStyles: undefined,
    });
  }

  addChartSeries(
    objectId: string,
    valuesSource: ChartRangeReference,
    options: { color?: string; name?: string } = {},
  ): SheetObject | null {
    if (!isValidChartSeriesRange(valuesSource, this.context)) return null;
    const object = this.context.engine.getSheetObject(objectId);
    if (!object || object.kind !== "chart") return null;
    const chartData = this.context.engine.getResolvedChartData(objectId);
    if (!chartData) return null;
    const normalizedColor = options.color === undefined
      ? undefined
      : normalizeDocumentColor(options.color);
    if (options.color !== undefined && !normalizedColor) return null;
    const series = this.createEditableSeriesSpecs(object, chartData);
    const name = options.name?.trim();
    series.push(normalizeChartSeriesCombination(object.chart?.type ?? "column", {
      ...(normalizedColor ? { color: normalizedColor } : {}),
      ...(name ? { name } : {}),
      valuesSource: {
        range: normalizeSelectionRange(valuesSource.range),
        sheetId: valuesSource.sheetId,
      },
    }));
    return this.updateChartSpec(objectId, {
      series,
      seriesStyles: undefined,
    });
  }

  moveChartSeries(
    objectId: string,
    seriesIndex: number,
    targetIndex: number,
  ): SheetObject | null {
    if (
      !Number.isInteger(seriesIndex)
      || !Number.isInteger(targetIndex)
      || seriesIndex < 0
      || targetIndex < 0
    ) {
      return null;
    }
    const object = this.context.engine.getSheetObject(objectId);
    if (!object || object.kind !== "chart") return null;
    const chartData = this.context.engine.getResolvedChartData(objectId);
    if (!chartData) return null;
    const series = this.createEditableSeriesSpecs(object, chartData);
    if (!series[seriesIndex] || !series[targetIndex]) return null;
    [series[seriesIndex], series[targetIndex]] = [series[targetIndex]!, series[seriesIndex]!];
    return this.updateChartSpec(objectId, {
      series,
      seriesStyles: undefined,
    });
  }

  removeChartSeries(objectId: string, seriesIndex: number): SheetObject | null {
    if (!Number.isInteger(seriesIndex) || seriesIndex < 0) return null;
    const object = this.context.engine.getSheetObject(objectId);
    if (!object || object.kind !== "chart") return null;
    const chartData = this.context.engine.getResolvedChartData(objectId);
    if (!chartData || chartData.series.length <= 1 || !chartData.series[seriesIndex]) {
      return null;
    }
    const series = this.createEditableSeriesSpecs(object, chartData)
      .filter((_, index) => index !== seriesIndex);
    return this.updateChartSpec(objectId, {
      series,
      seriesStyles: undefined,
    });
  }

  setChartCategorySource(
    objectId: string,
    source: ChartRangeReference | undefined,
  ): SheetObject | null {
    const object = this.context.engine.getSheetObject(objectId);
    if (!object || object.kind !== "chart") return null;
    if (source && !isValidChartSeriesRange(source, this.context)) return null;
    return this.updateChartSpec(objectId, {
      categorySource: source
        ? {
            range: normalizeSelectionRange(source.range),
            sheetId: source.sheetId,
          }
        : undefined,
    });
  }

  setChartSeriesName(
    objectId: string,
    seriesIndex: number,
    input: SpreadsheetChartSeriesNameInput,
  ): SheetObject | null {
    if (input.kind === "cell" && !isValidChartCellReference(input.source, this.context)) {
      return null;
    }
    return this.updateChartSeriesSpec(objectId, seriesIndex, (series) => {
      const next = { ...series };
      delete next.name;
      delete next.nameSource;
      if (input.kind === "cell") {
        next.nameSource = {
          cell: { ...input.source.cell },
          sheetId: input.source.sheetId,
        };
      } else if (input.kind === "text" && input.text.trim()) {
        next.name = input.text.trim();
      }
      return next;
    });
  }

  setChartSeriesRange(
    objectId: string,
    seriesIndex: number,
    target: SpreadsheetChartSeriesRangeTarget,
    source: ChartRangeReference | undefined,
  ): SheetObject | null {
    if (target === "values" && !source) return null;
    if (source && !isValidChartSeriesRange(source, this.context)) return null;
    return this.updateChartSeriesSpec(objectId, seriesIndex, (series) => {
      const next = { ...series };
      const normalizedSource = source
        ? {
            range: normalizeSelectionRange(source.range),
            sheetId: source.sheetId,
          }
        : undefined;
      if (target === "values") {
        delete next.sourceIndex;
        next.valuesSource = normalizedSource;
      } else if (target === "xValues") {
        next.xValuesSource = normalizedSource;
      } else {
        next.bubbleSizeSource = normalizedSource;
      }
      return next;
    });
  }

  setChartSeriesColor(
    objectId: string,
    seriesIndex: number,
    color: string | undefined,
  ): SheetObject | null {
    if (!Number.isInteger(seriesIndex) || seriesIndex < 0) return null;
    const object = this.context.engine.getSheetObject(objectId);
    if (!object || object.kind !== "chart") return null;

    const normalizedColor = color === undefined ? undefined : normalizeDocumentColor(color);
    if (color !== undefined && !normalizedColor) return null;

    const chartData = this.context.engine.getResolvedChartData(objectId);
    if (!chartData?.series[seriesIndex]) return null;

    const series = this.createEditableSeriesSpecs(object, chartData, false);
    if (!series[seriesIndex]) return null;
    const nextSeries: ChartSeriesSpec = {
      ...series[seriesIndex],
    };
    if (normalizedColor) {
      nextSeries.color = normalizedColor;
    } else {
      delete nextSeries.color;
    }
    series[seriesIndex] = nextSeries;

    return this.updateChartSpec(objectId, { series, seriesStyles: undefined });
  }

  setChartSeriesStyle(
    objectId: string,
    seriesIndex: number,
    style: ChartSeriesStyle | undefined,
  ): SheetObject | null {
    if (!Number.isInteger(seriesIndex) || seriesIndex < 0) return null;
    const object = this.context.engine.getSheetObject(objectId);
    if (!object || object.kind !== "chart") return null;
    const chartData = this.context.engine.getResolvedChartData(objectId);
    if (!chartData?.series[seriesIndex]) return null;

    const normalizedStyle = normalizeChartSeriesStyle(style);
    const series = this.createEditableSeriesSpecs(object, chartData, false);
    const nextSeries: ChartSeriesSpec = { ...series[seriesIndex] };
    if (normalizedStyle) {
      nextSeries.style = normalizedStyle;
    } else {
      delete nextSeries.style;
    }
    series[seriesIndex] = nextSeries;
    return this.updateChartSpec(objectId, { series, seriesStyles: undefined });
  }

  private createEditableSeriesSpecs(
    object: SheetObject,
    chartData: ResolvedChartData,
    materializeEffectiveColors = true,
  ): ChartSeriesSpec[] {
    return chartData.series.map((item, index): ChartSeriesSpec => {
      const existing = object.chart?.series?.[index];
      const legacy = normalizeChartSeriesStyle(object.chart?.seriesStyles?.[index]);
      const legacyStyle = legacy
        ? normalizeChartSeriesStyle({
            fill: legacy.fill,
            line: legacy.line,
            marker: legacy.marker,
          })
        : undefined;
      const sourceIndex = existing?.sourceIndex ?? item.sourceIndex;
      return {
        ...(materializeEffectiveColors
          ? { color: getChartSeriesColor(object.chart, item, index) }
          : {}),
        ...(legacy?.color ? { color: legacy.color } : {}),
        ...(legacyStyle ? { style: legacyStyle } : {}),
        ...existing,
        ...(sourceIndex !== null && sourceIndex !== undefined
          ? { sourceIndex }
          : {}),
      };
    });
  }

  setChartCategoryColor(
    objectId: string,
    categoryIndex: number,
    color: string | undefined,
  ): SheetObject | null {
    if (!Number.isInteger(categoryIndex) || categoryIndex < 0) return null;
    const object = this.context.engine.getSheetObject(objectId);
    if (!object || object.kind !== "chart") return null;

    const normalizedColor = color === undefined ? undefined : normalizeDocumentColor(color);
    if (color !== undefined && !normalizedColor) return null;

    const chartData = this.context.engine.getResolvedChartData(objectId);
    if (chartData?.categories[categoryIndex] === undefined) return null;

    const categoryStyles: ChartSeriesStyle[] = Array.from(
      { length: Math.max(object.chart?.categoryStyles?.length ?? 0, categoryIndex + 1) },
      (_, index) => ({ ...(object.chart?.categoryStyles?.[index] ?? {}) }),
    );
    if (normalizedColor) {
      categoryStyles[categoryIndex] = { color: normalizedColor };
    } else {
      categoryStyles[categoryIndex] = {};
    }

    return this.updateChartSpec(objectId, { categoryStyles });
  }

  setChartDataConfiguration(
    objectId: string,
    series: readonly ChartSeriesSpec[],
    categoryRange: SelectionRange | undefined,
  ): SheetObject | null {
    const object = this.context.engine.getSheetObject(objectId);
    if (!object || object.kind !== "chart" || series.length === 0) return null;
    const chartData = this.context.engine.getResolvedChartData(objectId);
    if (!chartData) return null;

    const chartType = object.chart?.type ?? "column";
    const normalizedSeries = series.map((item) => (
      normalizeChartSeriesCombination(chartType, item)
    ));
    const availableSourceIndexes = new Set(
      chartData.series.flatMap((item) => (
        item.sourceIndex === undefined ? [] : [item.sourceIndex]
      )),
    );
    const seenSourceIndexes = new Set<number>();
    for (const item of normalizedSeries) {
      if (item.sourceIndex !== undefined) {
        if (
          !Number.isInteger(item.sourceIndex)
          || !availableSourceIndexes.has(item.sourceIndex)
          || seenSourceIndexes.has(item.sourceIndex)
          || item.valuesSource
        ) {
          return null;
        }
        seenSourceIndexes.add(item.sourceIndex);
      } else if (!isValidChartSeriesRange(item.valuesSource, this.context)) {
        return null;
      }
      if (
        item.nameSource
        && (
          !this.context.engine.getSheet(item.nameSource.sheetId)
          || !Number.isInteger(item.nameSource.cell.row)
          || !Number.isInteger(item.nameSource.cell.col)
          || item.nameSource.cell.row < 0
          || item.nameSource.cell.col < 0
        )
      ) {
        return null;
      }
    }

    const normalizedCategoryRange = categoryRange
      ? normalizeSelectionRange(categoryRange)
      : undefined;
    if (normalizedCategoryRange) {
      const bounds = normalizeBounds(normalizedCategoryRange);
      const rowCount = bounds.bottomRight.row - bounds.topLeft.row + 1;
      const colCount = bounds.bottomRight.col - bounds.topLeft.col + 1;
      if (rowCount > 1 && colCount > 1) {
        return null;
      }
    }

    return this.updateChartSpec(objectId, {
      categorySource: normalizedCategoryRange
        ? {
            range: normalizedCategoryRange,
            sheetId: this.getChartSourceSheetId(object.chart?.source, object.sheetId),
          }
        : undefined,
      series: normalizedSeries,
      seriesStyles: undefined,
    });
  }

  setChartLegendVisible(objectId: string, visible: boolean): SheetObject | null {
    return this.updateChartSpec(objectId, { showLegend: visible });
  }

  setChartSourceOrientation(
    objectId: string,
    orientation: ChartSourceOrientation,
  ): SheetObject | null {
    const object = this.context.engine.getSheetObject(objectId);
    if (!object || object.kind !== "chart" || !object.chart?.source) return null;
    return this.updateChartSource(objectId, {
      ...object.chart.source,
      orientation,
    });
  }

  setChartSourceRange(objectId: string, range: SelectionRange): SheetObject | null {
    const object = this.context.engine.getSheetObject(objectId);
    if (!object || object.kind !== "chart") return null;
    const source = object.chart?.source?.kind === "range"
      ? object.chart.source
      : null;
    const normalized = normalizeSelectionRange(range);
    return this.updateChartSource(objectId, {
      kind: "range",
      sheetId: source?.sheetId ?? object.sheetId,
      range: normalized,
      orientation: source?.orientation ?? getDefaultChartOrientation({
        topLeft: normalized.start,
        bottomRight: normalized.end,
      }),
    });
  }

  duplicateObject(objectId: string): SheetObject | null {
    const object = this.context.withDocumentHistoryResult(
      () => this.context.engine.duplicateSheetObject(objectId),
      (result) => result !== null,
    );
    if (!object) return null;
    this.context.setState({
      ...this.context.resetEditingState(object.sheetId),
      selectedSheetObjectId: object.id,
    });
    return object;
  }

  deleteObject(objectId: string): boolean {
    const removed = this.context.withDocumentHistoryResult(
      () => this.context.engine.removeSheetObject(objectId),
      (result) => result,
    );
    if (!removed) return false;
    if (this.context.getState().selectedSheetObjectId === objectId) {
      this.context.setState({ selectedSheetObjectId: null });
    }
    return true;
  }

  dispatchCommand(command: unknown): boolean {
    if (!isSheetObjectCommand(command)) return false;

    switch (command.kind) {
      case "createChartSheetObject":
        return this.createChartObject(command.anchor) !== null;
      case "createChartFromSelection":
        return this.createChartFromSelection(command.anchor) !== null;
      case "updateChartSpec":
        return this.updateChartSpec(command.objectId, command.spec) !== null;
      case "updateChartSource":
        return this.updateChartSource(command.objectId, command.source) !== null;
      case "setChartTitle":
        return this.setChartTitle(command.objectId, command.title) !== null;
      case "setChartType":
        return this.setChartType(command.objectId, command.chartType) !== null;
      case "updateChartAxis":
        return this.updateChartAxis(command.objectId, command.axis, command.patch) !== null;
      case "updateChartDataLabels":
        return this.updateChartDataLabels(command.objectId, command.patch) !== null;
      case "updateChartDataOptions":
        return this.updateChartDataOptions(command.objectId, command.patch) !== null;
      case "updateChartDisplayOptions":
        return this.updateChartDisplayOptions(command.objectId, command.patch) !== null;
      case "updateChartLegend":
        return this.updateChartLegend(command.objectId, command.patch) !== null;
      case "updateChartStyle":
        return this.updateChartStyle(command.objectId, command.patch) !== null;
      case "setChartSeriesAxisGroup":
        return this.setChartSeriesAxisGroup(
          command.objectId,
          command.seriesIndex,
          command.axisGroup,
        ) !== null;
      case "setChartSeriesType":
        return this.setChartSeriesType(
          command.objectId,
          command.seriesIndex,
          command.chartType,
        ) !== null;
      case "addChartSeries":
        return this.addChartSeries(command.objectId, command.valuesSource, {
          color: command.color,
          name: command.name,
        }) !== null;
      case "moveChartSeries":
        return this.moveChartSeries(
          command.objectId,
          command.seriesIndex,
          command.targetIndex,
        ) !== null;
      case "removeChartSeries":
        return this.removeChartSeries(command.objectId, command.seriesIndex) !== null;
      case "setChartCategorySource":
        return this.setChartCategorySource(command.objectId, command.source) !== null;
      case "setChartSeriesName":
        return this.setChartSeriesName(
          command.objectId,
          command.seriesIndex,
          command.input,
        ) !== null;
      case "setChartSeriesRange":
        return this.setChartSeriesRange(
          command.objectId,
          command.seriesIndex,
          command.target,
          command.source,
        ) !== null;
      case "setChartSeriesColor":
        return this.setChartSeriesColor(command.objectId, command.seriesIndex, command.color) !== null;
      case "setChartSeriesStyle":
        return this.setChartSeriesStyle(command.objectId, command.seriesIndex, command.style) !== null;
      case "setChartCategoryColor":
        return this.setChartCategoryColor(command.objectId, command.categoryIndex, command.color) !== null;
      case "setChartDataConfiguration":
        return this.setChartDataConfiguration(
          command.objectId,
          command.series,
          command.categoryRange,
        ) !== null;
      case "setChartLegendVisible":
        return this.setChartLegendVisible(command.objectId, command.visible) !== null;
      case "setChartSourceOrientation":
        return this.setChartSourceOrientation(command.objectId, command.orientation) !== null;
      case "setChartSourceRange":
        return this.setChartSourceRange(command.objectId, command.range) !== null;
      case "selectSheetObject":
        return this.selectObject(command.objectId);
      case "updateSheetObjectAnchor":
        return this.updateObjectAnchor(command.objectId, command.anchor) !== null;
      case "moveSheetObject":
        return this.moveObject(command.objectId, command.deltaX, command.deltaY) !== null;
      case "resizeSheetObject":
        return this.resizeObject(command.objectId, command.width, command.height) !== null;
      case "duplicateSheetObject":
        return this.duplicateObject(command.objectId) !== null;
      case "deleteSheetObject":
        return this.deleteObject(command.objectId);
    }
  }
}

function isSheetObjectCommand(command: unknown): command is SpreadsheetSheetObjectCommand {
  if (!command || typeof command !== "object" || !("kind" in command)) return false;
  const kind = command.kind;
  return (
    kind === "createChartSheetObject"
    || kind === "createChartFromSelection"
    || kind === "updateChartSpec"
    || kind === "updateChartSource"
    || kind === "setChartTitle"
    || kind === "setChartType"
    || kind === "updateChartAxis"
    || kind === "updateChartDataLabels"
    || kind === "updateChartDataOptions"
    || kind === "updateChartDisplayOptions"
    || kind === "updateChartLegend"
    || kind === "updateChartStyle"
    || kind === "setChartSeriesAxisGroup"
    || kind === "setChartSeriesType"
    || kind === "addChartSeries"
    || kind === "moveChartSeries"
    || kind === "removeChartSeries"
    || kind === "setChartCategorySource"
    || kind === "setChartSeriesName"
    || kind === "setChartSeriesRange"
    || kind === "setChartSeriesColor"
    || kind === "setChartSeriesStyle"
    || kind === "setChartCategoryColor"
    || kind === "setChartDataConfiguration"
    || kind === "setChartLegendVisible"
    || kind === "setChartSourceOrientation"
    || kind === "setChartSourceRange"
    || kind === "selectSheetObject"
    || kind === "updateSheetObjectAnchor"
    || kind === "moveSheetObject"
    || kind === "resizeSheetObject"
    || kind === "duplicateSheetObject"
    || kind === "deleteSheetObject"
  );
}

function normalizeSelectionRange(range: Pick<SelectionRange, "start" | "end">): SelectionRange {
  const bounds = normalizeBounds(range);
  return {
    start: { ...bounds.topLeft },
    end: { ...bounds.bottomRight },
  };
}

function boundsAreSingleCell(bounds: { topLeft: CellCoord; bottomRight: CellCoord }): boolean {
  return bounds.topLeft.row === bounds.bottomRight.row
    && bounds.topLeft.col === bounds.bottomRight.col;
}

/**
 * Ranges taller than wide read categories down the rows (series in columns);
 * wider ranges read categories across the columns.
 */
function getDefaultChartOrientation(
  bounds: { topLeft: CellCoord; bottomRight: CellCoord },
): ChartSourceOrientation {
  const rowCount = bounds.bottomRight.row - bounds.topLeft.row + 1;
  const colCount = bounds.bottomRight.col - bounds.topLeft.col + 1;
  return rowCount >= colCount ? "columns" : "rows";
}

function isValidChartSeriesRange(
  reference: ChartRangeReference | undefined,
  context: SheetObjectSessionContext,
): boolean {
  if (!reference || !context.engine.getSheet(reference.sheetId)) return false;
  const bounds = normalizeBounds(reference.range);
  const rowCount = bounds.bottomRight.row - bounds.topLeft.row + 1;
  const colCount = bounds.bottomRight.col - bounds.topLeft.col + 1;
  return !(rowCount > 1 && colCount > 1);
}

function isValidChartCellReference(
  reference: NonNullable<ChartSeriesSpec["nameSource"]>,
  context: SheetObjectSessionContext,
): boolean {
  return Boolean(
    context.engine.getSheet(reference.sheetId)
    && Number.isInteger(reference.cell.row)
    && Number.isInteger(reference.cell.col)
    && reference.cell.row >= 0
    && reference.cell.col >= 0
  );
}
