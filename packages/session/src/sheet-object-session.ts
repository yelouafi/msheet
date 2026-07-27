import type {
  CellCoord,
  ChartAxesSpec,
  ChartAxisGroup,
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
  createChartRenderReadModel,
  getChartCategoryColor,
  type ChartRenderReadModel,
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
  chartRenderReadModelByObjectId: Record<string, ChartRenderReadModel | null>;
  objects: readonly SheetObject[];
  resolvedChartDataByObjectId: Record<string, ResolvedChartData | null>;
  selectedObjectId: string | null;
}

export interface SpreadsheetChartEditorSeriesReadModel {
  axisGroup: ChartAxisGroup;
  bubbleSizeRangeText: string;
  bubbleSizeSheetId: string;
  chartTypeOverride: ChartType | null;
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
  formatChartSourceRange(range: Pick<SelectionRange, "start" | "end">): string;
  getChartSourceHighlightRefs(
    ranges: readonly SpreadsheetChartSourceHighlightRange[],
  ): FormulaRef[];
  getChartEditorReadModel(): SpreadsheetChartEditorReadModel | null;
  getReadModel(): SpreadsheetSheetObjectReadModel;
  parseChartSourceRangeText(text: string): SelectionRange | null;
  setChartType(objectId: string, chartType: ChartType): SheetObject | null;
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
    const resolvedChartDataByObjectId: Record<string, ResolvedChartData | null> = {};
    const chartRenderReadModelByObjectId: Record<string, ChartRenderReadModel | null> = {};
    for (const object of objects) {
      if (object.kind !== "chart") {
        resolvedChartDataByObjectId[object.id] = null;
        chartRenderReadModelByObjectId[object.id] = null;
        continue;
      }

      const data = this.context.engine.getResolvedChartData(object.id);
      resolvedChartDataByObjectId[object.id] = data;
      chartRenderReadModelByObjectId[object.id] = createChartRenderReadModel({
        chart: object.chart,
        data,
        fallbackTitle: object.name,
        formatAxisValue: (value, numberFormat) => (
          this.createDisplayFormatValueFormatter(numberFormat)(value)
        ),
        formatValue: this.createChartValueFormatter(object, data),
      });
    }

    return {
      activeSheetId: state.activeSheetId,
      chartRenderReadModelByObjectId,
      objects,
      resolvedChartDataByObjectId,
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
    const chartRenderModel = createChartRenderReadModel({
      chart: object.chart,
      data: chartData,
      fallbackTitle: object.name,
      formatAxisValue: (value, numberFormat) => (
        this.createDisplayFormatValueFormatter(numberFormat)(value)
      ),
      formatValue: this.createChartValueFormatter(object, chartData),
    });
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
      series: chartRenderModel.series.map((series) => {
        const resolvedSeries = chartData?.series[series.index];
        const spec = chartSpec.series?.[series.index];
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
        return {
          axisGroup: spec?.axisGroup ?? "primary",
          bubbleSizeRangeText: spec?.bubbleSizeSource
            ? this.formatChartSourceRange(spec.bubbleSizeSource.range)
            : "",
          bubbleSizeSheetId: spec?.bubbleSizeSource?.sheetId ?? sourceSheetId,
          chartTypeOverride: spec?.chartType ?? null,
          color: series.color,
          index: series.index,
          name: series.name,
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

  /**
   * Charts inherit their number formatting from the first value cell that
   * carries a display format, mirroring how spreadsheet apps format axes.
   */
  private createChartValueFormatter(
    object: { chart?: ChartSheetObjectSpec; sheetId: string },
    data: ResolvedChartData | null,
  ): ((value: number) => string) | undefined {
    if (!data) return undefined;
    const sourceSheetId = this.getChartSourceSheetId(object.chart?.source, object.sheetId);
    for (const [index, series] of data.series.entries()) {
      const sheetId = object.chart?.series?.[index]?.valuesSource?.sheetId ?? sourceSheetId;
      for (const cell of series.valueCells ?? []) {
        const displayFormat = this.context.engine
          .getCellData(sheetId, cell.row, cell.col)?.format?.displayFormat;
        if (displayFormat && displayFormat !== DISPLAY_FORMAT_PLAIN_TEXT) {
          return this.createDisplayFormatValueFormatter(displayFormat);
        }
      }
    }
    return undefined;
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

  private createDisplayFormatValueFormatter(displayFormat: string): (value: number) => string {
    const settings = this.context.engine.getSettings();
    return (value) => formatCellValue(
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
    return this.updateChartSpec(objectId, { type: chartType });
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

    const series = this.createEditableSeriesSpecs(object, chartData);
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
    const series = this.createEditableSeriesSpecs(object, chartData);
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
      return {
        ...(legacy?.color ? { color: legacy.color } : {}),
        ...(legacyStyle ? { style: legacyStyle } : {}),
        ...existing,
        sourceIndex: existing?.sourceIndex ?? item.sourceIndex ?? index,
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

    const availableSourceIndexes = new Set(
      chartData.series.flatMap((item) => (
        item.sourceIndex === undefined ? [] : [item.sourceIndex]
      )),
    );
    const seenSourceIndexes = new Set<number>();
    for (const item of series) {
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
      series: series.map((item) => ({ ...item })),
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
