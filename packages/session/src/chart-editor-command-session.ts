import { normalizeBounds } from "@msheet/core/bounds";
import {
  normalizeChartSeriesStyle,
  normalizeChartSpec,
} from "@msheet/core/charts";
import { normalizeDocumentColor } from "@msheet/core/document-colors";
import type {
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
  ResolvedBubbleChartDefinition,
  ResolvedBubbleRoleDefinition,
  ResolvedBubbleSeriesDefinition,
} from "@msheet/workbook";
import type {
  ChartEditorCommandContext,
  SpreadsheetChartAxisKey,
  SpreadsheetChartDisplayOptionsPatch,
  SpreadsheetChartSeriesNameInput,
  SpreadsheetChartSeriesRangeTarget,
} from "./chart-editor-command-types";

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
    const bubbleDefinition = object.chart?.type === "bubble"
      ? this.context.engine.getResolvedBubbleChartDefinition(object.id)
      : null;
    const firstVisibleSeries = chartType === "pie"
      ? this.context.engine.getResolvedChartData(objectId)?.series[0]
      : undefined;
    const materializedPieSeries: ChartSeriesSpec[] | undefined = chartType === "pie"
      ? bubbleDefinition?.mode === "implicit"
        ? this.createImplicitBubblePieSeriesSpecs(object, bubbleDefinition)
        : this.createEditableSeriesSpecs(object)?.map((series) => {
            if (object.chart?.type !== "bubble" || !series.valuesSource) {
              return series;
            }
            // Outside Bubble, a series cannot durably carry sourceIndex and an
            // explicit Y range at the same time. The explicit X/Y/size roles
            // remain authoritative, so omit only the redundant source index
            // while Pie owns the spec.
            const { sourceIndex: _sourceIndex, ...explicitRoles } = series;
            return explicitRoles;
          })
      : undefined;
    const presentationSeries = chartType === "pie"
      ? materializedPieSeries ?? object.chart?.series
      : object.chart?.series;
    const implicitBubbleSeries = bubbleDefinition?.mode === "implicit"
      ? bubbleDefinition.series[0]
      : undefined;
    let normalizedSeries = presentationSeries?.map((series) => (
      normalizeChartSeriesCombination(chartType, series)
    ));
    if (
      chartType === "bubble"
      && object.chart?.type === "pie"
      && object.chart.source?.kind === "range"
      && normalizedSeries?.length === 3
      && normalizedSeries.every((series) => (
        series.sourceIndex !== undefined
        && !series.valuesSource
        && !series.xValuesSource
        && !series.bubbleSizeSource
      ))
      && new Set(normalizedSeries.map((series) => series.sourceIndex)).size === 3
      && normalizedSeries.every((series) => (
        series.sourceIndex !== undefined
        && series.sourceIndex >= 0
        && series.sourceIndex < 3
      ))
    ) {
      // Pie keeps its active series in slot zero. Restore the canonical
      // source-index order required by implicit Bubble role inference before
      // changing the owner type back to Bubble.
      normalizedSeries = [...normalizedSeries].sort((left, right) => (
        (left.sourceIndex ?? 0) - (right.sourceIndex ?? 0)
      ));
    }
    const semanticPresentationIndex = firstVisibleSeries?.semanticKey
      ? presentationSeries?.findIndex((series) => (
          series.semanticKey === firstVisibleSeries.semanticKey
        )) ?? -1
      : -1;
    const preferredSourceIndex = firstVisibleSeries?.sourceIndex
      ?? implicitBubbleSeries?.sourceIndex;
    const sourcePresentationIndex = semanticPresentationIndex < 0
      && preferredSourceIndex !== undefined
      ? presentationSeries?.findIndex((series) => (
          series.sourceIndex === preferredSourceIndex
        )) ?? -1
      : -1;
    const visiblePresentationIndex = semanticPresentationIndex >= 0
      ? semanticPresentationIndex
      : firstVisibleSeries?.presentationIndex !== undefined
        ? firstVisibleSeries.presentationIndex
        : sourcePresentationIndex >= 0
          ? sourcePresentationIndex
          : implicitBubbleSeries?.specIndex ?? 0;
    const activePieSeriesIndex = normalizedSeries?.[visiblePresentationIndex]
      ? visiblePresentationIndex
      : 0;
    const pieSeries = normalizedSeries && normalizedSeries.length > 0
      ? [
          normalizedSeries[activePieSeriesIndex]!,
          ...normalizedSeries.filter((_, index) => index !== activePieSeriesIndex),
        ]
      : undefined;
    return this.updateChartSpec(objectId, {
      // Pie exposes only slot zero, but the remaining materialized specs stay
      // dormant so switching back to a multi-series family restores them.
      // Prefer the first currently visible durable identity; slot zero is the
      // safe fallback when no series is currently renderable.
      series: chartType === "pie" ? pieSeries : normalizedSeries,
      ...(materializedPieSeries ? { seriesStyles: undefined } : {}),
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
    if (object.chart?.type === "pie") return null;
    const series = this.createEditableSeriesSpecs(object);
    if (!series) return null;
    const normalizedColor = options.color === undefined
      ? undefined
      : normalizeDocumentColor(options.color);
    if (options.color !== undefined && !normalizedColor) return null;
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
    const series = this.createEditableSeriesSpecs(object);
    if (!series) return null;
    const sourcePresentationIndex = this.getGenericSeriesPresentationIndex(
      object,
      seriesIndex,
    );
    const targetPresentationIndex = this.getGenericSeriesPresentationIndex(
      object,
      targetIndex,
    );
    if (
      sourcePresentationIndex === null
      || targetPresentationIndex === null
      || !series[sourcePresentationIndex]
      || !series[targetPresentationIndex]
    ) return null;
    [series[sourcePresentationIndex], series[targetPresentationIndex]] = [
      series[targetPresentationIndex]!,
      series[sourcePresentationIndex]!,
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
    const series = this.createEditableSeriesSpecs(object);
    const presentationIndex = this.getGenericSeriesPresentationIndex(
      object,
      seriesIndex,
    );
    if (
      !series
      || series.length <= 1
      || presentationIndex === null
      || !series[presentationIndex]
    ) {
      return null;
    }
    const nextSeries = series.filter((_, index) => index !== presentationIndex);
    return this.updateChartSpec(objectId, {
      series: nextSeries,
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
    const object = this.context.engine.getSheetObject(objectId);
    if (!object || object.kind !== "chart") return null;
    if (target === "values" && !source && object.chart?.type !== "bubble") return null;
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
    const visibleCategoryIndexes = chartData?.categoryIndexes
      ?? chartData?.categories.map((_, index) => index);
    if (!visibleCategoryIndexes?.includes(categoryIndex)) return null;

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
    const bubbleDefinition = object.chart?.type === "bubble"
      ? this.context.engine.getResolvedBubbleChartDefinition(objectId)
      : null;
    if (!chartData && !bubbleDefinition) return null;

    const chartType = object.chart?.type ?? "column";
    if (chartType === "pie" && series.length !== 1) return null;
    const durableChartData = chartType === "bubble"
      ? chartData
      : this.context.engine.getResolvedChartData(objectId, {
          ...object.chart?.dataOptions,
          includeFilteredRows: true,
          includeHiddenColumns: true,
          includeHiddenRows: true,
        }) ?? chartData;
    const normalizedSeries = series.map((item) => (
      normalizeChartSeriesCombination(chartType, item)
    ));
    const availableSourceIndexes = new Set(
      chartType === "bubble"
        ? bubbleDefinition?.configuredSourceIndexes ?? []
        : (durableChartData?.series ?? []).flatMap((item) => (
            item.sourceIndex === undefined ? [] : [item.sourceIndex]
          )),
    );
    const seenSourceIndexes = new Set<number>();
    for (const item of normalizedSeries) {
      if (chartType === "bubble") {
        const hasExplicitBubbleRole = Boolean(
          item.valuesSource || item.xValuesSource || item.bubbleSizeSource,
        );
        if (
          item.sourceIndex !== undefined
          && (
            !Number.isInteger(item.sourceIndex)
            || !availableSourceIndexes.has(item.sourceIndex)
          )
        ) {
          return null;
        }
        if (item.sourceIndex !== undefined && !hasExplicitBubbleRole) {
          if (seenSourceIndexes.has(item.sourceIndex)) return null;
          seenSourceIndexes.add(item.sourceIndex);
        }
        if (
          item.valuesSource
          && !isValidChartSeriesRange(item.valuesSource, this.context)
        ) {
          return null;
        }
        if (
          item.xValuesSource
          && !isValidChartSeriesRange(item.xValuesSource, this.context)
        ) {
          return null;
        }
        if (
          item.bubbleSizeSource
          && !isValidChartSeriesRange(item.bubbleSizeSource, this.context)
        ) {
          return null;
        }
        if (
          item.sourceIndex === undefined
          && !hasExplicitBubbleRole
        ) {
          return null;
        }
      } else if (item.sourceIndex !== undefined) {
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
    const bubbleDefinition = object.chart?.type === "bubble"
      ? this.context.engine.getResolvedBubbleChartDefinition(object.id)
      : null;
    const bubbleSeries = bubbleDefinition?.series[seriesIndex];
    const chartData = bubbleDefinition
      ? null
      : this.context.engine.getResolvedChartData(object.id);
    if (!bubbleSeries && !chartData?.series[seriesIndex]) return null;
    if (
      bubbleDefinition?.mode === "implicit"
      && bubbleSeries
      && preserveImplicitBubbleConfiguration
    ) {
      const implicitSeries = this.createImplicitBubbleSeriesSpecs(object);
      const current = implicitSeries[bubbleSeries.specIndex];
      if (!current) return null;
      const next = normalizeChartSeriesCombination(
        object.chart?.type ?? "bubble",
        update(current),
      );
      if (
        next.sourceIndex === bubbleSeries.sourceIndex
        && !next.valuesSource
        && !next.xValuesSource
        && !next.bubbleSizeSource
      ) {
        implicitSeries[bubbleSeries.specIndex] = next;
        return this.updateChartSpec(objectId, {
          series: implicitSeries,
          seriesStyles: undefined,
        });
      }
    }

    const series = this.createEditableSeriesSpecs(object, materializeEffectiveColors);
    if (!series) return null;
    const presentationIndex = bubbleSeries
      ? seriesIndex
      : this.getGenericSeriesPresentationIndex(object, seriesIndex);
    if (presentationIndex === null) return null;
    const current = series[presentationIndex];
    if (!current) return null;
    series[presentationIndex] = normalizeChartSeriesCombination(
      object.chart?.type ?? "column",
      update(current),
    );
    return this.updateChartSpec(objectId, {
      series,
      seriesStyles: undefined,
    });
  }

  private createEditableSeriesSpecs(
    object: SheetObject,
    materializeEffectiveColors = true,
  ): ChartSeriesSpec[] | null {
    const bubbleDefinition = object.chart?.type === "bubble"
      ? this.context.engine.getResolvedBubbleChartDefinition(object.id)
      : null;
    if (bubbleDefinition) {
      return bubbleDefinition.series.map((definition, index) => (
        this.createEditableBubbleSeriesSpec(
          object,
          definition,
          index,
          materializeEffectiveColors,
        )
      ));
    }

    const chartData = this.context.engine.getResolvedChartData(object.id);
    if (!chartData) return null;
    if (object.chart?.pivotChart) {
      const authoredSeries = object.chart.series ?? [];
      const createLegacyPresentation = (presentationIndex: number) => {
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
        return {
          ...(legacy?.color ? { color: legacy.color } : {}),
          ...(legacyStyle ? { style: legacyStyle } : {}),
        };
      };
      const editableSeries: ChartSeriesSpec[] = authoredSeries.map(
        (existing, presentationIndex) => ({
          ...createLegacyPresentation(presentationIndex),
          ...existing,
        }),
      );
      for (const [visibleIndex, item] of chartData.series.entries()) {
        const semanticIndex = item.semanticKey
          ? authoredSeries.findIndex((candidate) => (
              candidate.semanticKey === item.semanticKey
            ))
          : -1;
        const legacyIndex = semanticIndex < 0
          ? authoredSeries.findIndex((candidate) => (
              candidate.semanticKey === undefined
              && candidate.sourceIndex === item.sourceIndex
            ))
          : -1;
        const presentationIndex = semanticIndex >= 0
          ? semanticIndex
          : legacyIndex >= 0
            ? legacyIndex
            : editableSeries.length;
        const existing = editableSeries[presentationIndex];
        editableSeries[presentationIndex] = {
          ...createLegacyPresentation(presentationIndex),
          ...(materializeEffectiveColors
            ? { color: getChartSeriesColor(object.chart, item, visibleIndex) }
            : {}),
          ...existing,
          ...(item.semanticKey ? { semanticKey: item.semanticKey } : {}),
          ...(existing?.sourceIndex !== undefined
            ? { sourceIndex: existing.sourceIndex }
            : item.sourceIndex !== undefined ? { sourceIndex: item.sourceIndex } : {}),
        };
      }
      return editableSeries;
    }

    const durableChartData = this.context.engine.getResolvedChartData(object.id, {
      ...object.chart?.dataOptions,
      includeFilteredRows: true,
      includeHiddenColumns: true,
      includeHiddenRows: true,
    }) ?? chartData;
    const authoredSeries = object.chart?.series;
    const durableSeriesCount = authoredSeries?.length
      ?? durableChartData.series.length;
    const resolvedByPresentationIndex = new Map<number, ResolvedChartData["series"][number]>();
    for (const [index, item] of durableChartData.series.entries()) {
      resolvedByPresentationIndex.set(
        item.presentationIndex ?? item.sourceIndex ?? index,
        item,
      );
    }
    return Array.from({ length: durableSeriesCount }, (_, presentationIndex): ChartSeriesSpec => {
      const existing = authoredSeries?.[presentationIndex];
      const item = resolvedByPresentationIndex.get(presentationIndex) ?? {
        name: existing?.name ?? `Series ${presentationIndex + 1}`,
        presentationIndex,
        ...(existing?.sourceIndex !== undefined
          ? { sourceIndex: existing.sourceIndex }
          : {}),
        values: [],
      };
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
      const sourceIndex = existing?.sourceIndex
        ?? item.sourceIndex
        ?? (authoredSeries ? undefined : presentationIndex);
      return {
        ...(materializeEffectiveColors
          ? { color: getChartSeriesColor(object.chart, item, presentationIndex) }
          : {}),
        ...(legacy?.color ? { color: legacy.color } : {}),
        ...(legacyStyle ? { style: legacyStyle } : {}),
        ...existing,
        ...(sourceIndex !== undefined ? { sourceIndex } : {}),
      };
    });
  }

  private getGenericSeriesPresentationIndex(
    object: SheetObject,
    editorIndex: number,
  ): number | null {
    if (object.chart?.type === "bubble") return editorIndex;
    const resolved = this.context.engine.getResolvedChartData(object.id)
      ?.series[editorIndex];
    if (!resolved) return null;
    if (object.chart?.pivotChart && resolved.semanticKey) {
      const semanticIndex = object.chart.series?.findIndex((candidate) => (
        candidate.semanticKey === resolved.semanticKey
      )) ?? -1;
      if (semanticIndex >= 0) return semanticIndex;
    }
    return resolved.presentationIndex ?? resolved.sourceIndex ?? editorIndex;
  }

  private createEditableBubbleSeriesSpec(
    object: SheetObject,
    definition: ResolvedBubbleSeriesDefinition,
    editorIndex: number,
    materializeEffectiveColors: boolean,
  ): ChartSeriesSpec {
    const existing = object.chart?.series?.[definition.specIndex];
    const legacy = normalizeChartSeriesStyle(
      object.chart?.seriesStyles?.[definition.specIndex],
    );
    const legacyStyle = legacy
      ? normalizeChartSeriesStyle({
          fill: legacy.fill,
          line: legacy.line,
          marker: legacy.marker,
        })
      : undefined;
    const effectiveSeries: ResolvedChartData["series"][number] = {
      ...(definition.presentation.axisGroup
        ? { axisGroup: definition.presentation.axisGroup }
        : {}),
      ...(definition.presentation.chartType
        ? { chartType: definition.presentation.chartType }
        : {}),
      ...(definition.presentation.color
        ? { color: definition.presentation.color }
        : {}),
      ...(definition.label ? { label: definition.label } : {}),
      presentationIndex: definition.specIndex,
      ...(definition.sourceIndex !== undefined
        ? { sourceIndex: definition.sourceIndex }
        : {}),
      name: definition.name,
      values: definition.roles.y?.values ?? [],
    };
    const derivedNameSource = definition.nameOrigin.kind === "sourceLabel"
      ? definition.nameOrigin.reference
      : undefined;
    const derivedName = definition.nameOrigin.kind === "sourceLabel"
      && !derivedNameSource
      ? definition.name
      : undefined;
    const ySource = definition.roles.y?.origin.kind === "range"
      ? definition.roles.y.origin.reference
      : undefined;
    const sizeSource = getBubbleRoleReference(definition.roles.size);
    const xSource = getBubbleRoleReference(definition.roles.x);
    const sourceIndex = definition.roles.y?.origin.kind === "sourceSeries"
      ? definition.roles.y.origin.sourceIndex
      : definition.sourceIndex;

    return normalizeChartSeriesCombination(object.chart?.type ?? "bubble", {
      ...(materializeEffectiveColors
        ? { color: getChartSeriesColor(object.chart, effectiveSeries, editorIndex) }
        : {}),
      ...(legacy?.color ? { color: legacy.color } : {}),
      ...(legacyStyle ? { style: legacyStyle } : {}),
      ...(sizeSource
        ? { bubbleSizeSource: cloneChartRangeReference(sizeSource) }
        : {}),
      ...(derivedNameSource ? { nameSource: derivedNameSource } : {}),
      ...(derivedName ? { name: derivedName } : {}),
      ...(ySource ? { valuesSource: cloneChartRangeReference(ySource) } : {}),
      ...(xSource
        ? { xValuesSource: cloneChartRangeReference(xSource) }
        : {}),
      ...(sourceIndex !== undefined ? { sourceIndex } : {}),
      ...existing,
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

  private createImplicitBubblePieSeriesSpecs(
    object: SheetObject,
    definition: ResolvedBubbleChartDefinition,
  ): ChartSeriesSpec[] {
    const implicitSeries = this.createImplicitBubbleSeriesSpecs(object);
    for (const [editorIndex, bubbleSeries] of definition.series.entries()) {
      if (bubbleSeries.sourceIndex === undefined) continue;
      const existing = implicitSeries[bubbleSeries.sourceIndex];
      if (!existing) continue;
      const {
        bubbleSizeSource: _bubbleSizeSource,
        valuesSource: _valuesSource,
        xValuesSource: _xValuesSource,
        ...presentation
      } = this.createEditableBubbleSeriesSpec(
        object,
        bubbleSeries,
        editorIndex,
        true,
      );
      implicitSeries[bubbleSeries.sourceIndex] = {
        ...existing,
        ...presentation,
        sourceIndex: bubbleSeries.sourceIndex,
      };
    }
    return implicitSeries;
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

function cloneChartRangeReference(
  reference: ChartRangeReference,
): ChartRangeReference {
  return {
    range: {
      start: { ...reference.range.start },
      end: { ...reference.range.end },
    },
    sheetId: reference.sheetId,
  };
}

function getBubbleRoleReference(
  role: ResolvedBubbleRoleDefinition | undefined,
): ChartRangeReference | undefined {
  return role?.origin.kind === "range"
    ? role.origin.reference
    : role?.reference;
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
