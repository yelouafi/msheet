import { normalizeBounds } from "@msheet/core/bounds";
import {
  normalizeChartSeriesStyle,
  normalizeChartSpec,
} from "@msheet/core/charts";
import { normalizeDocumentColor } from "@msheet/core/document-colors";
import type {
  CellCoord,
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
  SelectionRange,
  SheetObject,
} from "@msheet/core/types";
import {
  getChartSeriesColor,
  normalizeChartSeriesCombination,
} from "@msheet/charts";
import type {
  ChartEditorCommandContext,
  SpreadsheetChartAxisKey,
  SpreadsheetChartDisplayOptionsPatch,
  SpreadsheetChartSeriesNameInput,
  SpreadsheetChartSeriesRangeTarget,
} from "./chart-editor-command-types";
import {
  getInferredBubbleSeriesContext,
  getUnfilteredBubbleDataOptions,
} from "./inferred-bubble-series";

/**
 * Owns semantic chart mutations for the sheet-object facet.
 *
 * Keeping this separate makes SheetObjectSessionFacet an orchestration facade:
 * the facet owns object selection/lifecycle while this class owns chart-spec
 * normalization, validation, and history-aware updates.
 */
export class ChartEditorCommandSession {
  constructor(private readonly context: ChartEditorCommandContext) {}

  updateChartSpec(
    objectId: string,
    spec: ChartSheetObjectSpec,
  ): SheetObject | null {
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

  updateChartSource(
    objectId: string,
    source: ChartDataSource | undefined,
  ): SheetObject | null {
    if (this.isPivotChart(objectId)) return null;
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

  addChartSeries(
    objectId: string,
    valuesSource: ChartRangeReference,
    options: { color?: string; name?: string } = {},
  ): SheetObject | null {
    if (this.isPivotChart(objectId)) return null;
    if (!isValidChartSeriesRange(valuesSource, this.context)) return null;
    const object = this.context.engine.getSheetObject(objectId);
    if (!object || object.kind !== "chart") return null;
    const chartData = this.getEditableChartData(object);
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
    if (this.isPivotChart(objectId)) return null;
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
    const chartData = this.getEditableChartData(object);
    if (!chartData) return null;
    const series = this.createEditableSeriesSpecs(object, chartData);
    if (!series[seriesIndex] || !series[targetIndex]) return null;
    [series[seriesIndex], series[targetIndex]] = [
      series[targetIndex]!,
      series[seriesIndex]!,
    ];
    return this.updateChartSpec(objectId, {
      series,
      seriesStyles: undefined,
    });
  }

  removeChartSeries(
    objectId: string,
    seriesIndex: number,
  ): SheetObject | null {
    if (this.isPivotChart(objectId)) return null;
    if (!Number.isInteger(seriesIndex) || seriesIndex < 0) return null;
    const object = this.context.engine.getSheetObject(objectId);
    if (!object || object.kind !== "chart") return null;
    const chartData = this.getEditableChartData(object);
    if (
      !chartData
      || chartData.series.length <= 1
      || !chartData.series[seriesIndex]
    ) {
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
    if (this.isPivotChart(objectId)) return null;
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
    if (input.kind === "cell" && this.isPivotChart(objectId)) return null;
    if (
      input.kind === "cell"
      && !isValidChartCellReference(input.source, this.context)
    ) {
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
    if (this.isPivotChart(objectId)) return null;
    if (target === "values" && !source) return null;
    if (source && !isValidChartSeriesRange(source, this.context)) return null;
    return this.updateChartSeriesSpec(
      objectId,
      seriesIndex,
      (series) => {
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
      },
      true,
      false,
    );
  }

  setChartSeriesColor(
    objectId: string,
    seriesIndex: number,
    color: string | undefined,
  ): SheetObject | null {
    if (!Number.isInteger(seriesIndex) || seriesIndex < 0) return null;
    const normalizedColor = color === undefined
      ? undefined
      : normalizeDocumentColor(color);
    if (color !== undefined && !normalizedColor) return null;
    return this.updateChartSeriesSpec(objectId, seriesIndex, (series) => {
      const next = { ...series };
      if (normalizedColor) {
        next.color = normalizedColor;
      } else {
        delete next.color;
      }
      return next;
    }, false);
  }

  setChartSeriesStyle(
    objectId: string,
    seriesIndex: number,
    style: ChartSeriesStyle | undefined,
  ): SheetObject | null {
    if (!Number.isInteger(seriesIndex) || seriesIndex < 0) return null;
    const normalizedStyle = normalizeChartSeriesStyle(style);
    return this.updateChartSeriesSpec(objectId, seriesIndex, (series) => {
      const next = { ...series };
      if (normalizedStyle) {
        next.style = normalizedStyle;
      } else {
        delete next.style;
      }
      return next;
    }, false);
  }

  setChartCategoryColor(
    objectId: string,
    categoryIndex: number,
    color: string | undefined,
  ): SheetObject | null {
    if (!Number.isInteger(categoryIndex) || categoryIndex < 0) return null;
    const object = this.context.engine.getSheetObject(objectId);
    if (!object || object.kind !== "chart") return null;

    const normalizedColor = color === undefined
      ? undefined
      : normalizeDocumentColor(color);
    if (color !== undefined && !normalizedColor) return null;

    const chartData = this.context.engine.getResolvedChartData(objectId);
    if (chartData?.categories[categoryIndex] === undefined) return null;

    const categoryStyles: ChartSeriesStyle[] = Array.from(
      {
        length: Math.max(
          object.chart?.categoryStyles?.length ?? 0,
          categoryIndex + 1,
        ),
      },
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
    if (this.isPivotChart(objectId)) return null;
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
        && !isValidChartCellReference(item.nameSource, this.context)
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
            sheetId: this.getChartSourceSheetId(
              object.chart?.source,
              object.sheetId,
            ),
          }
        : undefined,
      series: normalizedSeries,
      seriesStyles: undefined,
    });
  }

  setChartLegendVisible(
    objectId: string,
    visible: boolean,
  ): SheetObject | null {
    return this.updateChartSpec(objectId, { showLegend: visible });
  }

  setChartSourceOrientation(
    objectId: string,
    orientation: ChartSourceOrientation,
  ): SheetObject | null {
    if (this.isPivotChart(objectId)) return null;
    const object = this.context.engine.getSheetObject(objectId);
    if (!object || object.kind !== "chart" || !object.chart?.source) return null;
    return this.updateChartSource(objectId, {
      ...object.chart.source,
      orientation,
    });
  }

  setChartSourceRange(
    objectId: string,
    range: SelectionRange,
    sheetId?: string,
  ): SheetObject | null {
    if (this.isPivotChart(objectId)) return null;
    const object = this.context.engine.getSheetObject(objectId);
    if (!object || object.kind !== "chart") return null;
    const source = object.chart?.source?.kind === "range"
      ? object.chart.source
      : null;
    const sourceSheetId = sheetId ?? source?.sheetId ?? object.sheetId;
    if (!this.context.engine.getSheet(sourceSheetId)) return null;
    const normalized = normalizeSelectionRange(range);
    return this.updateChartSource(objectId, {
      kind: "range",
      sheetId: sourceSheetId,
      range: normalized,
      orientation: source?.orientation ?? getDefaultChartOrientation({
        topLeft: normalized.start,
        bottomRight: normalized.end,
      }),
    });
  }

  private updateChartSeriesSpec(
    objectId: string,
    seriesIndex: number,
    update: (series: ChartSeriesSpec) => ChartSeriesSpec,
    materializeEffectiveColors = true,
    preserveImplicitBubbleConfiguration = true,
  ): SheetObject | null {
    if (!Number.isInteger(seriesIndex) || seriesIndex < 0) return null;
    const object = this.context.engine.getSheetObject(objectId);
    if (!object || object.kind !== "chart") return null;
    const chartData = this.getEditableChartData(object);
    if (!chartData?.series[seriesIndex]) return null;
    const inferredBubble = getInferredBubbleSeriesContext(
      object.chart,
      chartData,
      seriesIndex,
    );
    if (inferredBubble && preserveImplicitBubbleConfiguration) {
      const implicitSeries = this.createImplicitBubbleSeriesSpecs(object);
      const current = implicitSeries[inferredBubble.sourceIndex];
      if (!current) return null;
      const next = normalizeChartSeriesCombination(
        object.chart?.type ?? "bubble",
        update(current),
      );
      if (
        next.sourceIndex === inferredBubble.sourceIndex
        && !next.valuesSource
        && !next.xValuesSource
        && !next.bubbleSizeSource
      ) {
        implicitSeries[inferredBubble.sourceIndex] = next;
        return this.updateChartSpec(objectId, {
          series: implicitSeries,
          seriesStyles: undefined,
        });
      }
    }

    const series = this.createEditableSeriesSpecs(
      object,
      chartData,
      materializeEffectiveColors,
    );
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

  private getEditableChartData(object: SheetObject): ResolvedChartData | null {
    const visibleChartData = this.context.engine.getResolvedChartData(object.id);
    if (object.chart?.type !== "bubble") return visibleChartData;

    const unfilteredChartData = this.context.engine.getResolvedChartData(
      object.id,
      getUnfilteredBubbleDataOptions(object.chart),
    );
    return unfilteredChartData
      && getInferredBubbleSeriesContext(object.chart, unfilteredChartData, 0)
      ? unfilteredChartData
      : visibleChartData;
  }

  private createEditableSeriesSpecs(
    object: SheetObject,
    chartData: ResolvedChartData,
    materializeEffectiveColors = true,
  ): ChartSeriesSpec[] {
    const sourceSheetId = this.getChartSourceSheetId(
      object.chart?.source,
      object.sheetId,
    );
    return chartData.series.map((item, index): ChartSeriesSpec => {
      const inferredBubble = getInferredBubbleSeriesContext(
        object.chart,
        chartData,
        index,
      );
      const existing = object.chart?.pivotChart
        ? object.chart.series?.find((series) => series.sourceIndex === index)
        : inferredBubble
          ? object.chart?.series?.find((series) => (
              series.sourceIndex === inferredBubble.sourceIndex
            ))
          : object.chart?.series?.[index];
      const editableExisting = object.chart?.pivotChart && existing
        ? {
            ...(existing.axisGroup ? { axisGroup: existing.axisGroup } : {}),
            ...(existing.chartType ? { chartType: existing.chartType } : {}),
            ...(existing.color ? { color: existing.color } : {}),
            ...(existing.name ? { name: existing.name } : {}),
            ...(existing.style ? { style: existing.style } : {}),
            sourceIndex: index,
          }
        : existing;
      const presentationIndex = inferredBubble?.sourceIndex ?? index;
      const legacy = normalizeChartSeriesStyle(
        object.chart?.seriesStyles?.[presentationIndex],
      );
      const legacyStyle = legacy
        ? normalizeChartSeriesStyle({
            fill: legacy.fill,
            line: legacy.line,
            marker: legacy.marker,
          })
        : undefined;
      const sourceIndex = editableExisting?.sourceIndex ?? item.sourceIndex;
      const inferredBubbleSizeSource = inferredBubble?.bubbleSizeSource
        ?? createChartRangeReferenceFromCells(item.bubbleSizeCells, sourceSheetId);
      const inferredXValuesSource = inferredBubble?.xValuesSource
        ?? createChartRangeReferenceFromCells(item.xValueCells, sourceSheetId);
      const inferredNameSource = inferredBubble?.nameSource
        && !editableExisting?.name
        && !editableExisting?.nameSource
        ? inferredBubble.nameSource
        : undefined;
      const colorChart = inferredBubble
        ? {
            ...object.chart,
            series: editableExisting ? [editableExisting] : undefined,
            seriesStyles: legacy ? [legacy] : undefined,
          }
        : object.chart;
      return {
        ...(materializeEffectiveColors
          ? { color: getChartSeriesColor(colorChart, item, index) }
          : {}),
        ...(legacy?.color ? { color: legacy.color } : {}),
        ...(legacyStyle ? { style: legacyStyle } : {}),
        ...(inferredBubbleSizeSource ? { bubbleSizeSource: inferredBubbleSizeSource } : {}),
        ...(inferredNameSource ? { nameSource: inferredNameSource } : {}),
        ...(inferredXValuesSource ? { xValuesSource: inferredXValuesSource } : {}),
        ...editableExisting,
        ...(sourceIndex !== null && sourceIndex !== undefined
          ? { sourceIndex }
          : {}),
      };
    });
  }

  private createImplicitBubbleSeriesSpecs(object: SheetObject): ChartSeriesSpec[] {
    return Array.from({ length: 3 }, (_, sourceIndex): ChartSeriesSpec => {
      const existing = object.chart?.series?.find((series) => (
        series.sourceIndex === sourceIndex
      ));
      const legacy = normalizeChartSeriesStyle(
        object.chart?.seriesStyles?.[sourceIndex],
      );
      const legacyStyle = legacy
        ? normalizeChartSeriesStyle({
            fill: legacy.fill,
            line: legacy.line,
            marker: legacy.marker,
          })
        : undefined;
      return normalizeChartSeriesCombination(object.chart?.type ?? "bubble", {
        ...(legacy?.color ? { color: legacy.color } : {}),
        ...(legacyStyle ? { style: legacyStyle } : {}),
        ...existing,
        sourceIndex,
      });
    });
  }

  private getChartSourceSheetId(
    source: ChartDataSource | undefined,
    fallbackSheetId: string,
  ): string {
    switch (source?.kind) {
      case "range":
        return source.sheetId;
      case "table":
        return this.context.engine.getTable(source.tableId)?.sheetId
          ?? fallbackSheetId;
      case "namedRange":
        return this.context.engine.getNamedRange(source.name, fallbackSheetId)?.sheetId
          ?? fallbackSheetId;
      case "pivotTableResult":
        return this.context.engine.getPivotTable(source.pivotTableId)?.sheetId
          ?? fallbackSheetId;
      default:
        return fallbackSheetId;
    }
  }

  private isPivotChart(objectId: string): boolean {
    const object = this.context.engine.getSheetObject(objectId);
    return object?.kind === "chart" && object.chart?.pivotChart === true;
  }
}

function normalizeSelectionRange(
  range: Pick<SelectionRange, "start" | "end">,
): SelectionRange {
  const bounds = normalizeBounds(range);
  return {
    start: { ...bounds.topLeft },
    end: { ...bounds.bottomRight },
  };
}

function createChartRangeReferenceFromCells(
  cells: readonly CellCoord[] | undefined,
  sheetId: string,
): ChartRangeReference | undefined {
  if (!cells || cells.length === 0) return undefined;
  const first = cells[0]!;
  const isContiguousColumn = cells.every((cell, index) => (
    cell.col === first.col && cell.row === first.row + index
  ));
  const isContiguousRow = cells.every((cell, index) => (
    cell.row === first.row && cell.col === first.col + index
  ));
  if (!isContiguousColumn && !isContiguousRow) return undefined;

  return {
    range: {
      start: { ...first },
      end: { ...cells[cells.length - 1]! },
    },
    sheetId,
  };
}

function getDefaultChartOrientation(
  bounds: {
    topLeft: SelectionRange["start"];
    bottomRight: SelectionRange["end"];
  },
): ChartSourceOrientation {
  const rowCount = bounds.bottomRight.row - bounds.topLeft.row + 1;
  const colCount = bounds.bottomRight.col - bounds.topLeft.col + 1;
  return rowCount >= colCount ? "columns" : "rows";
}

function isValidChartSeriesRange(
  reference: ChartRangeReference | undefined,
  context: ChartEditorCommandContext,
): boolean {
  if (!reference || !context.engine.getSheet(reference.sheetId)) return false;
  const bounds = normalizeBounds(reference.range);
  const rowCount = bounds.bottomRight.row - bounds.topLeft.row + 1;
  const colCount = bounds.bottomRight.col - bounds.topLeft.col + 1;
  return !(rowCount > 1 && colCount > 1);
}

function isValidChartCellReference(
  reference: NonNullable<ChartSeriesSpec["nameSource"]>,
  context: ChartEditorCommandContext,
): boolean {
  return Boolean(
    context.engine.getSheet(reference.sheetId)
    && Number.isInteger(reference.cell.row)
    && Number.isInteger(reference.cell.col)
    && reference.cell.row >= 0
    && reference.cell.col >= 0
  );
}
