import {pivotNameKey} from "@msheet/core";
import {chartCategoryLineOrientation, chartCategorySourceLine, chartDataCategoryPoints, chartRangeSourceBounds, dedupeChartCategoryLines, chartSourceLineIdentity, chartSourceLineMatchesPoints, resolveChartCategoryStyles} from "@msheet/workbook-runtime";
import {createPivotGeneratedRegion, resolvePivotChartData} from "@msheet/pivot";
import { normalizeChartSpec, positionChartCategoryStyles } from "@msheet/core/charts";
import {OFFICE_COLOR_THEME} from "@msheet/core/colors";
import { cellKey } from "@msheet/core/cell-address";
import { isNumericValue, numberBackend } from "@msheet/core/numeric";
import type {
  ChartAxisSpec,
  ChartCategoryStyle,
  ChartCellReference,
  ChartRangeReference,
  ChartSeriesSpec,
  ChartSeriesStyle,
  ChartSheetObject,
  ChartTextSpec,
  ImageSheetObject,
} from "@msheet/core/types";
import {
  getChartCategoryColor,
  getChartSeriesColor,
  resolveBubbleChart,
  resolveRangeChartData,
  type ResolvedBubbleChartDefinition,
  type ResolvedBubbleRoleDefinition,
  type ResolvedBubbleSeriesDefinition,
} from "@msheet/charts";
import type {XlsxBridgePivotTableV6, XlsxBridgeDocument} from "./xlsx-bridge-document";
import {
  XlsxWorkbookFormatError,
  type XlsxCoreChartAxisRecord,
  type XlsxCoreChartCellReferenceRecord,
  type XlsxCoreChartRangeReferenceRecord,
  type XlsxCoreChartRecord,
  type XlsxCoreChartSeriesRecord,
  type XlsxCoreChartSeriesStyleRecord,
  type XlsxCoreChartTextRecord,
  type XlsxCoreImageRecord,
  type XlsxCoreWorkbookRecord,
} from "@msheet/xlsx";
import { decodeBase64, encodeBase64 } from "./binary-base64";
import type { PreparedPivotExport } from "./xlsx-codec-pivots";
import { WarningBag } from "./xlsx-codec-shared";
function coreChartRangeToState(
  reference: XlsxCoreChartRangeReferenceRecord | undefined,
  sheetOrder: readonly string[],
): ChartRangeReference | undefined {
  if (!reference) return undefined;
  const sheetId = sheetOrder[reference.sheetIndex];
  return sheetId ? {
    sheetId,
    range: {
      start: { ...reference.range.start },
      end: { ...reference.range.end },
    },
  } : undefined;
}

/** Each XLSX point index's cells (category label, then every series value), counted
 * through the workbook's category-point rule: only cells inside the chart source.
 * Range and table sources have bounds here; a named source arrives as its range. */
function vectorCategoryPoints(
  chart: Parameters<typeof chartCategoryLineOrientation>[0],
  vectors: readonly (ChartRangeReference | undefined)[],
  tables: XlsxBridgeDocument["tables"] = {},
) {
  const table = chart.source?.kind === "table" && Object.hasOwn(tables, chart.source.tableId) ? tables[chart.source.tableId] : undefined;
  const cells = vectors.map((reference) => reference
    ? chartRangeCells(reference).map((cell) => ({ ...cell, sheetId: reference.sheetId })) : []);
  const [labels = [], ...values] = cells;
  const count = Math.max(0, ...cells.map((vector) => vector.length));
  return chartDataCategoryPoints({
    categories: Array.from({ length: count }, (_, index) => ({ index, cell: labels[index] ?? null })),
    series: values.map((vector) => ({ points: vector.map((cell, index) => ({ index, y: { cell } })) })),
  }, table ? [{ sheetId: table.sheetId, range: table.range }] : chartRangeSourceBounds(chart.source));
}

/** XLSX data points are positional. A chart that keys category styles by line gets the
 * line of the source cells at each point's index; a point whose cells form no line is lost. */
function coreCategoryStylesToState(
  styles: readonly (XlsxCoreChartSeriesStyleRecord | undefined)[] | undefined,
  chart: Parameters<typeof chartCategoryLineOrientation>[0],
  vectors: readonly (ChartRangeReference | undefined)[],
  warnings: WarningBag,
  sheetName: string,
): ChartCategoryStyle[] | undefined {
  const orientation = chartCategoryLineOrientation(chart);
  if (!styles || !orientation) return styles?.map((style) => ({ ...style }));
  const points = vectorCategoryPoints(chart, vectors);
  const result: ChartCategoryStyle[] = [];
  styles.forEach((style, index) => {
    if (!style || Object.keys(style).length === 0) return;
    const sourceLine = chartCategorySourceLine(chart, points.get(index) ?? []);
    if (sourceLine) result.push({ ...style, sourceLine });
    else warnings.add("charts", "A chart data-point style whose cells do not form one category line was not imported.", sheetName);
  });
  const unique = dedupeChartCategoryLines(result, orientation);
  if (unique.length < result.length) warnings.add("charts", "Chart data-point styles that share one category line were imported once.", sheetName);
  return unique.length > 0 ? unique : undefined;
}

/** Export resolves category lines with the workbook's predicate against the exported
 * point cells, then writes the styles at those point indexes. */
function stateCategoryStylesToPositional(
  chart: ChartSheetObject["chart"] & object,
  series: readonly XlsxCoreChartSeriesRecord[],
  state: XlsxBridgeDocument,
  warnings: WarningBag,
  sheetName: string,
): ChartCategoryStyle[] | undefined {
  if (!chart.categoryStyles || !chartCategoryLineOrientation(chart)) return chart.categoryStyles;
  const points = vectorCategoryPoints(chart, [series[0]?.categorySource, ...series.map((item) => item.valuesSource)].map((reference) => {
    const sheetId = reference ? state.sheetOrder[reference.sheetIndex] : undefined;
    return reference && sheetId ? { sheetId, range: reference.range } : undefined;
  }), state.tables);
  const resolved = resolveChartCategoryStyles(chart, [...points].map(([index, categoryPoints]) => ({ index, points: categoryPoints })));
  if (resolved.size < chart.categoryStyles.length) {
    warnings.add("charts", "A chart category style whose category is not in the exported data was not exported.", sheetName);
  }
  return positionChartCategoryStyles(chart.categoryStyles, resolved);
}

function chartRangeCells(reference: ChartRangeReference): Array<{ col: number; row: number }> {
  const { start, end } = reference.range;
  if (start.row !== end.row && start.col !== end.col) return [];
  const length = Math.max(
    Math.abs(end.row - start.row),
    Math.abs(end.col - start.col),
  ) + 1;
  const rowStep = Math.sign(end.row - start.row);
  const colStep = Math.sign(end.col - start.col);
  return Array.from({ length }, (_, index) => ({
    col: start.col + colStep * index,
    row: start.row + rowStep * index,
  }));
}

function areChartCellsNumeric(
  state: XlsxBridgeDocument,
  sheetId: string,
  cells: readonly { col: number; row: number }[],
): boolean {
  const sheet = state.sheets[sheetId];
  return !!sheet && cells.length > 0 && cells.every((cell) => {
    const value = sheet.cells[cellKey(cell.row, cell.col)]?.value;
    return isNumericValue(value) && Number.isFinite(value.value);
  });
}


function coreChartCellToState(
  reference: XlsxCoreChartCellReferenceRecord | undefined,
  sheetOrder: readonly string[],
): ChartCellReference | undefined {
  if (!reference) return undefined;
  const sheetId = sheetOrder[reference.sheetIndex];
  return sheetId ? {
    sheetId,
    cell: { row: reference.row, col: reference.col },
  } : undefined;
}


function coreChartTextToState(
  source: XlsxCoreChartTextRecord | undefined,
  sheetOrder: readonly string[],
): ChartTextSpec | undefined {
  if (!source) return undefined;
  const reference = coreChartCellToState(source.source, sheetOrder);
  return {
    ...(source.text ? { text: source.text } : {}),
    ...(reference ? { source: reference } : {}),
    ...(source.style ? { style: { ...source.style } } : {}),
  };
}


function coreChartAxisToState(
  source: XlsxCoreChartAxisRecord | undefined,
  sheetOrder: readonly string[],
): ChartAxisSpec | undefined {
  if (!source) return undefined;
  const { majorGridlines, minorGridlines, title, ...rest } = source;
  const mappedTitle = coreChartTextToState(title, sheetOrder);
  return {
    ...rest,
    ...(majorGridlines
      ? { majorGridlines: { ...majorGridlines } }
      : {}),
    ...(minorGridlines
      ? { minorGridlines: { ...minorGridlines } }
      : {}),
    ...(mappedTitle ? { title: mappedTitle } : {}),
  };
}


export function coreChartsToState(
  source: XlsxCoreWorkbookRecord,
  sheetOrder: readonly string[],
  pivotTables: Readonly<Record<string, XlsxBridgePivotTableV6>>,
  warnings: WarningBag,
): Record<string, ChartSheetObject> {
  const result: Record<string, ChartSheetObject> = {};
  source.sheets.forEach((sheet, sheetIndex) => {
    const sheetId = sheetOrder[sheetIndex];
    if (!sheetId) return;
    (sheet.charts ?? []).forEach((chart, chartIndex) => {
      const pivotTable = chart.pivotSource
        ? Object.values(pivotTables).find((candidate) => (
            pivotNameKey(candidate.name)
              === pivotNameKey(chart.pivotSource!.pivotTableName)
            && candidate.sheetId === sheetOrder[chart.pivotSource!.sheetIndex ?? sheetIndex]
          ))
        : undefined;
      if (chart.pivotSource && !pivotTable) {
        warnings.add(
          "charts",
          `A PivotChart targeting ${JSON.stringify(chart.pivotSource.pivotTableName)} could not be matched to an imported PivotTable.`,
          sheet.name,
        );
        return;
      }
      const id = `xlsx-chart-${sheetIndex + 1}-${chartIndex + 1}`;
      // Without a category reference, OOXML uses ordinal labels for the full
      // explicit value series. Its synthesized bounding range is not an authored
      // header-bearing source and must not shorten those labels on import.
      const explicitOrdinalSeries = chart.series.length > 0
        && chart.series.every(series => series.valuesSource)
        && !chart.series[0]?.categorySource;
      const sourceReference = pivotTable || explicitOrdinalSeries
        ? undefined
        : coreChartRangeToState(chart.source, sheetOrder);
      const categorySource = pivotTable ? undefined : coreChartRangeToState(
        chart.series[0]?.categorySource,
        sheetOrder,
      );
      const titleSource = coreChartCellToState(chart.titleSource, sheetOrder);
      const primaryCategoryAxis = coreChartAxisToState(
        chart.axes?.primaryCategory,
        sheetOrder,
      );
      const primaryValueAxis = coreChartAxisToState(
        chart.axes?.primaryValue,
        sheetOrder,
      );
      const secondaryCategoryAxis = coreChartAxisToState(
        chart.axes?.secondaryCategory,
        sheetOrder,
      );
      const secondaryValueAxis = coreChartAxisToState(
        chart.axes?.secondaryValue,
        sheetOrder,
      );
      const importedSeries = chart.type === "pie"
        ? chart.series.slice(0, 1)
        : chart.series;
      if (chart.type === "pie" && chart.series.length > 1) {
        warnings.add(
          "charts",
          "A Pie chart with multiple series was imported using only its first series; Pie charts are single-series.",
          sheet.name,
        );
      }
      const series = importedSeries.map((candidate, seriesIndex): ChartSeriesSpec => {
        const nameSource = pivotTable
          ? undefined
          : coreChartCellToState(candidate.nameSource, sheetOrder);
        const valuesSource = pivotTable
          ? undefined
          : coreChartRangeToState(candidate.valuesSource, sheetOrder);
        const xValuesSource = pivotTable
          ? undefined
          : coreChartRangeToState(candidate.xValuesSource, sheetOrder);
        const bubbleSizeSource = pivotTable
          ? undefined
          : coreChartRangeToState(candidate.bubbleSizeSource, sheetOrder);
        return {
          ...(pivotTable ? { sourceIndex: seriesIndex } : {}),
          ...(candidate.axisGroup === "secondary" ? { axisGroup: "secondary" as const } : {}),
          ...(candidate.chartType ? { chartType: candidate.chartType } : {}),
          ...(candidate.name ? { name: candidate.name } : {}),
          ...(nameSource ? { nameSource } : {}),
          ...(valuesSource ? { valuesSource } : {}),
          ...(xValuesSource ? { xValuesSource } : {}),
          ...(bubbleSizeSource ? { bubbleSizeSource } : {}),
          ...(candidate.style ? { style: { ...candidate.style } } : {}),
        };
      });
      const categoryStyles = coreCategoryStylesToState(chart.categoryStyles, {
        pivotChart: Boolean(pivotTable),
        source: sourceReference && chart.source ? { kind: "range", ...sourceReference, orientation: chart.source.orientation } : undefined,
      }, [categorySource, ...series.map((item) => item.valuesSource)], warnings, sheet.name);
      result[id] = {
        id,
        kind: "chart",
        name: chart.name,
        sheetId,
        anchor: {
          cell: { row: chart.anchor.row, col: chart.anchor.col },
          offsetX: chart.anchor.offsetX,
          offsetY: chart.anchor.offsetY,
          width: chart.anchor.width,
          height: chart.anchor.height,
        },
        zIndex: chart.zIndex,
        chart: normalizeChartSpec({
          type: chart.type,
          ...(pivotTable
            ? {
                pivotChart: true,
                source: {
                  kind: "pivotTableResult" as const,
                  orientation: "columns" as const,
                  pivotTableId: pivotTable.id,
                },
              }
            : sourceReference && chart.source
            ? {
                source: {
                  kind: "range",
                  sheetId: sourceReference.sheetId,
                  range: sourceReference.range,
                  orientation: chart.source.orientation,
                },
              }
            : {}),
          ...(categorySource ? { categorySource } : {}),
          series,
          ...(chart.title ? { title: chart.title } : {}),
          ...(titleSource || chart.titleOverlay || chart.titleStyle
            ? {
                titleOptions: {
                  ...(titleSource ? { source: titleSource } : {}),
                  ...(chart.titleOverlay ? { position: "overlay" as const } : {}),
                  ...(chart.titleStyle ? { style: { ...chart.titleStyle } } : {}),
                },
              }
            : {}),
          showTitle: chart.showTitle,
          showLegend: chart.showLegend,
          ...(chart.legendPosition || chart.legendOverlay !== undefined || chart.legendStyle
            ? {
                legend: {
                  ...(chart.legendPosition ? { position: chart.legendPosition } : {}),
                  ...(chart.legendOverlay !== undefined ? { overlay: chart.legendOverlay } : {}),
                  ...(chart.legendStyle ? { style: { ...chart.legendStyle } } : {}),
                },
              }
            : {}),
          showCategoryAxis: chart.showCategoryAxis,
          showValueAxis: chart.showValueAxis,
          showGridlines: chart.showGridlines,
          dataLabels: !!chart.dataLabels,
          ...(chart.dataLabels ? { dataLabelOptions: { ...chart.dataLabels } } : {}),
          ...(
            primaryCategoryAxis
            || primaryValueAxis
            || secondaryCategoryAxis
            || secondaryValueAxis
            ? {
                axes: {
                  ...(primaryCategoryAxis ? { primaryCategory: primaryCategoryAxis } : {}),
                  ...(primaryValueAxis ? { primaryValue: primaryValueAxis } : {}),
                  ...(secondaryCategoryAxis
                    ? { secondaryCategory: secondaryCategoryAxis }
                    : {}),
                  ...(secondaryValueAxis ? { secondaryValue: secondaryValueAxis } : {}),
                },
              }
            : {}),
          ...(categoryStyles ? { categoryStyles } : {}),
          ...(chart.chartAreaStyle || chart.plotAreaStyle
            ? {
                style: {
                  ...(chart.chartAreaStyle ? { chartArea: { ...chart.chartAreaStyle } } : {}),
                  ...(chart.plotAreaStyle ? { plotArea: { ...chart.plotAreaStyle } } : {}),
                },
              }
            : {}),
          ...(chart.blankCellMode || chart.includeHiddenRows !== undefined
            ? {
                dataOptions: {
                  ...(chart.blankCellMode ? { blankCellMode: chart.blankCellMode } : {}),
                  ...(chart.includeHiddenRows !== undefined
                    ? {
                        includeHiddenColumns: chart.includeHiddenRows,
                        includeFilteredRows: chart.includeHiddenRows,
                        includeHiddenRows: chart.includeHiddenRows,
                      }
                    : {}),
                },
              }
            : {}),
        }),
      };
    });
  });
  return result;
}


export function coreImagesToState(
  source: XlsxCoreWorkbookRecord,
  sheetOrder: readonly string[],
): Record<string, ImageSheetObject> {
  const result: Record<string, ImageSheetObject> = {};
  source.sheets.forEach((sheet, sheetIndex) => {
    const sheetId = sheetOrder[sheetIndex];
    if (!sheetId) return;
    (sheet.images ?? []).forEach((image, imageIndex) => {
      const id = `xlsx-image-${sheetIndex + 1}-${imageIndex + 1}`;
      result[id] = {
        id,
        kind: "image",
        name: image.name,
        sheetId,
        anchor: {
          cell: { row: image.anchor.row, col: image.anchor.col },
          offsetX: image.anchor.offsetX,
          offsetY: image.anchor.offsetY,
          width: image.anchor.width,
          height: image.anchor.height,
        },
        zIndex: image.zIndex,
        image: {
          contentType: image.contentType,
          data: encodeBase64(image.data),
          ...(image.description ? { description: image.description } : {}),
          ...(image.title ? { title: image.title } : {}),
        },
      };
    });
  });
  return result;
}


function stateChartRangeToCore(
  reference: ChartRangeReference,
  state: XlsxBridgeDocument,
): XlsxCoreChartRangeReferenceRecord {
  const sheetIndex = state.sheetOrder.indexOf(reference.sheetId);
  if (sheetIndex < 0) {
    throw new XlsxWorkbookFormatError("invalid-file", "A chart range targets a missing worksheet.");
  }
  return {
    sheetIndex,
    range: {
      start: { ...reference.range.start },
      end: { ...reference.range.end },
    },
  };
}


function stateChartCellToCore(
  reference: ChartCellReference,
  state: XlsxBridgeDocument,
): XlsxCoreChartCellReferenceRecord {
  const sheetIndex = state.sheetOrder.indexOf(reference.sheetId);
  if (sheetIndex < 0) {
    throw new XlsxWorkbookFormatError("invalid-file", "A chart text reference targets a missing worksheet.");
  }
  return { sheetIndex, row: reference.cell.row, col: reference.cell.col };
}


function stateChartTextToCore(
  source: ChartTextSpec | undefined,
  state: XlsxBridgeDocument,
): XlsxCoreChartTextRecord | undefined {
  if (!source) return undefined;
  return {
    ...(source.text ? { text: source.text } : {}),
    ...(source.source ? { source: stateChartCellToCore(source.source, state) } : {}),
    ...(source.style ? { style: { ...source.style } } : {}),
  };
}


function stateChartAxisToCore(
  source: ChartAxisSpec | undefined,
  state: XlsxBridgeDocument,
  warnings: WarningBag,
  sheetName: string,
): XlsxCoreChartAxisRecord | undefined {
  if (!source) return undefined;
  const { logBase, majorGridlines, minorGridlines, title, ...rest } = source;
  const invalidLogBase = source.logarithmic
    && logBase !== undefined
    && (logBase < 2 || logBase > 1_000);
  if (invalidLogBase) {
    warnings.add(
      "charts",
      `A logarithmic chart axis base outside Excel's supported 2–1000 range was normalized from ${logBase} to 10.`,
      sheetName,
    );
  }
  const mappedTitle = stateChartTextToCore(title, state);
  if (title?.source && title.text) {
    warnings.add(
      "charts",
      "An axis title with both literal text and a cell reference was exported using its cell reference; the literal text was not preserved.",
      sheetName,
    );
  }
  return {
    ...rest,
    ...(logBase !== undefined
      ? { logBase: invalidLogBase ? 10 : logBase }
      : {}),
    ...(majorGridlines ? { majorGridlines: { ...majorGridlines } } : {}),
    ...(minorGridlines ? { minorGridlines: { ...minorGridlines } } : {}),
    ...(mappedTitle ? { title: mappedTitle } : {}),
  };
}


function mergeChartSeriesStyles(
  legacy: ChartSeriesStyle | undefined,
  current: ChartSeriesStyle | undefined,
  color: string | undefined,
): XlsxCoreChartSeriesStyleRecord | undefined {
  if (!legacy && !current && !color) return undefined;
  const fill = legacy?.fill || current?.fill
    ? { ...legacy?.fill, ...current?.fill }
    : undefined;
  const line = legacy?.line || current?.line
    ? { ...legacy?.line, ...current?.line }
    : undefined;
  const marker = legacy?.marker || current?.marker
    ? {
        ...legacy?.marker,
        ...current?.marker,
        ...(legacy?.marker?.fill || current?.marker?.fill
          ? { fill: { ...legacy?.marker?.fill, ...current?.marker?.fill } }
          : {}),
        ...(legacy?.marker?.line || current?.marker?.line
          ? { line: { ...legacy?.marker?.line, ...current?.marker?.line } }
          : {}),
      }
    : undefined;
  return {
    ...(color || current?.color || legacy?.color
      ? { color: color ?? current?.color ?? legacy?.color }
      : {}),
    ...(fill ? { fill } : {}),
    ...(line ? { line } : {}),
    ...(marker ? { marker } : {}),
  };
}

function hasImplicitColorTransparency(
  style: XlsxCoreChartSeriesStyleRecord | undefined,
): boolean {
  const hasFallbackColor = Boolean(style?.color);
  return (
    ((style?.fill?.transparency ?? 0) > 0 && !style?.fill?.color && !hasFallbackColor)
    || ((style?.line?.transparency ?? 0) > 0 && !style?.line?.color && !hasFallbackColor)
    || (
      (style?.marker?.fill?.transparency ?? 0) > 0
      && !style?.marker?.fill?.color
      && !hasFallbackColor
    )
    || (
      (style?.marker?.line?.transparency ?? 0) > 0
      && !style?.marker?.line?.color
      && !hasFallbackColor
    )
  );
}

/** Full OOXML components must carry the app's current concrete presentation.
 * The shared chart helpers own fallback precedence and presentation indexes. */
function materializeChartColors(style: XlsxCoreChartSeriesStyleRecord | undefined, color: string,
  type: XlsxCoreChartRecord["type"]): XlsxCoreChartSeriesStyleRecord {
  const fill = style?.fill || (type !== "line" && type !== "scatter");
  const line = style?.line || type === "line" || type === "area" || type === "scatter" || type === "bubble";
  const markers = type === "line" || type === "scatter";
  return {
    ...style,
    ...(fill ? {fill: {...style?.fill, color: style?.fill?.color ?? style?.color ?? color}} : {}),
    ...(line ? {line: {...style?.line, color: style?.line?.color ?? style?.color ?? color}} : {}),
    ...(markers ? {marker: {...style?.marker,
      fill: {...style?.marker?.fill, color: style?.marker?.fill?.color ?? style?.color ?? color},
      line: {...style?.marker?.line, color: style?.marker?.line?.color ?? "#ffffff"},
    }} : {}),
  };
}


function xlsxChartSeriesCombination(
  baseType: NonNullable<ChartSeriesSpec["chartType"]>,
  series: ChartSeriesSpec,
): { axisGroup: "primary" | "secondary"; type: NonNullable<ChartSeriesSpec["chartType"]> } | undefined {
  const type = series.chartType ?? baseType;
  const compatible = baseType === "pie" || baseType === "doughnut"
    ? type === baseType
    : baseType === "bubble"
      ? type === "bubble"
    : baseType === "bar"
      ? type === "bar" || type === "line"
      : baseType === "scatter"
        ? type === "scatter"
        : type === "column" || type === "line" || type === "area" || type === "scatter";
  if (!compatible) return undefined;
  const requestedAxisGroup = series.axisGroup ?? "primary";
  if (baseType === "pie" || baseType === "doughnut") {
    return requestedAxisGroup === "primary" ? { axisGroup: "primary", type } : undefined;
  }
  if (baseType === "bubble") {
    return requestedAxisGroup === "primary" ? { axisGroup: "primary", type } : undefined;
  }
  if (type === "scatter" && baseType !== "scatter") {
    return requestedAxisGroup === "secondary" ? { axisGroup: "secondary", type } : undefined;
  }
  return { axisGroup: requestedAxisGroup, type };
}


function chartCellsToCoreRange(
  cells: readonly { row: number; col: number }[],
  sheetIndex: number,
): XlsxCoreChartRangeReferenceRecord | undefined {
  if (cells.length === 0) return undefined;
  const first = cells[0]!;
  const last = cells[cells.length - 1]!;
  const vertical = cells.every((cell, index) => (
    cell.col === first.col && cell.row === first.row + index
  ));
  const horizontal = cells.every((cell, index) => (
    cell.row === first.row && cell.col === first.col + index
  ));
  if (!vertical && !horizontal) return undefined;
  return {
    sheetIndex,
    range: {
      start: { ...first },
      end: { ...last },
    },
  };
}


function stateChartRecordToCore(
  object: ChartSheetObject,
  chart: ReturnType<typeof normalizeChartSpec>,
  chartType: XlsxCoreChartRecord["type"],
  source: XlsxCoreChartRecord["source"],
  series: readonly XlsxCoreChartSeriesRecord[],
  state: XlsxBridgeDocument,
  warnings: WarningBag,
  sheetName: string,
  pivotSource?: NonNullable<XlsxCoreChartRecord["pivotSource"]>,
): XlsxCoreChartRecord {
  const labelPosition = chart.dataLabelOptions?.position;
  if (labelPosition === "auto" || labelPosition === "callout") {
    warnings.add("charts", "An unsupported data-label position was normalized during export.", sheetName);
  }
  const includeHiddenRows = chart.dataOptions?.includeHiddenRows ?? true;
  const includeHiddenColumns = chart.dataOptions?.includeHiddenColumns ?? true;
  const includeFilteredRows = chart.dataOptions?.includeFilteredRows ?? true;
  if (
    includeHiddenRows !== includeHiddenColumns
    || includeHiddenRows !== includeFilteredRows
  ) {
    warnings.add(
      "charts",
      "Excel uses one chart visibility flag for hidden and filtered data; the strictest setting was exported.",
      sheetName,
    );
  }
  const hasSecondarySeries = series.some((candidate) => candidate.axisGroup === "secondary");
  if (!hasSecondarySeries && (chart.axes?.secondaryCategory || chart.axes?.secondaryValue)) {
    warnings.add("charts", "Unused secondary-axis settings were not exported.", sheetName);
  }
  const primaryCategoryAxis = stateChartAxisToCore(
    chart.axes?.primaryCategory,
    state,
    warnings,
    sheetName,
  );
  const primaryValueAxis = stateChartAxisToCore(
    chart.axes?.primaryValue,
    state,
    warnings,
    sheetName,
  );
  const secondaryCategoryAxis = hasSecondarySeries
    ? stateChartAxisToCore(chart.axes?.secondaryCategory, state, warnings, sheetName)
    : undefined;
  const secondaryValueAxis = hasSecondarySeries
    ? stateChartAxisToCore(chart.axes?.secondaryValue, state, warnings, sheetName)
    : undefined;
  const palette = state.colorTheme?.colors ?? OFFICE_COLOR_THEME.colors;
  const implicitAxes = chartType !== "pie" && chartType !== "doughnut"
    && ((chart.showCategoryAxis ?? true) || (chart.showValueAxis ?? true));
  const implicitDefaults = !chart.style?.chartArea?.fill?.color || !chart.style?.plotArea?.fill?.color
    || ((chart.showTitle ?? true) && !chart.titleOptions?.style?.color)
    || ((chart.showLegend ?? true) && !chart.legend?.style?.color)
    || implicitAxes
    || (chart.dataLabels && !chart.dataLabelOptions?.style?.color);
  if (implicitDefaults && (palette.dk1 !== OFFICE_COLOR_THEME.colors.dk1 || palette.lt1 !== OFFICE_COLOR_THEME.colors.lt1)) {
    warnings.add("charts", "Chart text, axis, gridline and background defaults follow the workbook theme in Excel and may differ from msheet.", sheetName);
  }
  const positionalStyles = stateCategoryStylesToPositional(chart, series, state, warnings, sheetName);
  let categoryStyles = positionalStyles?.map(style => mergeChartSeriesStyles(undefined, style, style.color) ?? {});
  if (chartType === "pie" || chartType === "doughnut") {
    const length = (reference: XlsxCoreChartRangeReferenceRecord | undefined) => reference
      ? Math.max(Math.abs(reference.range.end.row - reference.range.start.row), Math.abs(reference.range.end.col - reference.range.start.col)) + 1 : 0;
    const count = series.reduce((max, item) => Math.max(max, length(item.categorySource), length(item.valuesSource)), 0);
    categoryStyles = Array.from({length: Math.max(count, categoryStyles?.length ?? 0)}, (_, index) => index < count
      ? materializeChartColors(categoryStyles?.[index], getChartCategoryColor(positionalStyles, index, chart.style?.palette), chartType)
      : categoryStyles![index]);
  }
  return {
    name: object.name,
    zIndex: object.zIndex,
    anchor: {
      row: object.anchor.cell.row,
      col: object.anchor.cell.col,
      offsetX: object.anchor.offsetX,
      offsetY: object.anchor.offsetY,
      width: object.anchor.width,
      height: object.anchor.height,
    },
    type: chartType,
    ...(source ? { source } : {}),
    ...(pivotSource ? { pivotSource } : {}),
    series,
    ...(chart.title ? { title: chart.title } : {}),
    ...(chart.titleOptions?.source
      ? { titleSource: stateChartCellToCore(chart.titleOptions.source, state) }
      : {}),
    ...(chart.titleOptions?.position === "overlay" ? { titleOverlay: true } : {}),
    ...(chart.titleOptions?.style ? { titleStyle: { ...chart.titleOptions.style } } : {}),
    showTitle: chart.showTitle ?? true,
    showLegend: chart.showLegend ?? true,
    ...(chart.legend?.position ? { legendPosition: chart.legend.position } : {}),
    ...(chart.legend?.overlay !== undefined ? { legendOverlay: chart.legend.overlay } : {}),
    ...(chart.legend?.style ? { legendStyle: { ...chart.legend.style } } : {}),
    showCategoryAxis: chart.showCategoryAxis ?? true,
    showValueAxis: chart.showValueAxis ?? true,
    showGridlines: chart.showGridlines ?? true,
    ...(chart.dataLabels
      ? {
          dataLabels: {
            ...(labelPosition && labelPosition !== "auto" && labelPosition !== "callout"
              ? { position: labelPosition }
              : {}),
            ...(chart.dataLabelOptions?.showCategoryName !== undefined
              ? { showCategoryName: chart.dataLabelOptions.showCategoryName }
              : {}),
            ...(chart.dataLabelOptions?.showLegendKey !== undefined
              ? { showLegendKey: chart.dataLabelOptions.showLegendKey }
              : {}),
            ...(chart.dataLabelOptions?.showPercentage !== undefined
              ? { showPercentage: chart.dataLabelOptions.showPercentage }
              : {}),
            ...(chart.dataLabelOptions?.showSeriesName !== undefined
              ? { showSeriesName: chart.dataLabelOptions.showSeriesName }
              : {}),
            ...(chart.dataLabelOptions?.showValue !== undefined
              ? { showValue: chart.dataLabelOptions.showValue }
              : {}),
            ...(chart.dataLabelOptions?.numberFormat
              ? { numberFormat: chart.dataLabelOptions.numberFormat }
              : {}),
            ...(chart.dataLabelOptions?.separator !== undefined
              ? { separator: chart.dataLabelOptions.separator }
              : {}),
            ...(chart.dataLabelOptions?.style
              ? { style: { ...chart.dataLabelOptions.style } }
              : {}),
          },
        }
      : {}),
    ...(
      primaryCategoryAxis
      || primaryValueAxis
      || secondaryCategoryAxis
      || secondaryValueAxis
      ? {
          axes: {
            ...(primaryCategoryAxis ? { primaryCategory: primaryCategoryAxis } : {}),
            ...(primaryValueAxis ? { primaryValue: primaryValueAxis } : {}),
            ...(secondaryCategoryAxis ? { secondaryCategory: secondaryCategoryAxis } : {}),
            ...(secondaryValueAxis ? { secondaryValue: secondaryValueAxis } : {}),
          },
        }
      : {}),
    ...(categoryStyles ? {categoryStyles} : {}),
    ...(chart.style?.chartArea ? { chartAreaStyle: { ...chart.style.chartArea } } : {}),
    ...(chart.style?.plotArea ? { plotAreaStyle: { ...chart.style.plotArea } } : {}),
    ...(chart.dataOptions?.blankCellMode
      ? { blankCellMode: chart.dataOptions.blankCellMode }
      : {}),
    includeHiddenRows: includeHiddenRows && includeHiddenColumns && includeFilteredRows,
  };
}


const UNFILTERED_BUBBLE_DATA_OPTIONS = {
  includeFilteredRows: true,
  includeHiddenColumns: true,
  includeHiddenRows: true,
} as const;


function resolveBubbleChartDefinitionForExport(
  chart: ReturnType<typeof normalizeChartSpec>,
  state: XlsxBridgeDocument,
): ResolvedBubbleChartDefinition | null {
  return resolveBubbleChart(chart, UNFILTERED_BUBBLE_DATA_OPTIONS, {
    createRangeOptions: (sheetId) => {
      const sheet = state.sheets[sheetId];
      return sheet
        ? { getCellData: (row, col) => sheet.cells[cellKey(row, col)] }
        : null;
    },
    resolveSourceData: (source) => {
      if (source.kind !== "range") return null;
      const sheet = state.sheets[source.sheetId];
      return sheet
        ? resolveRangeChartData(source, {
            getCellData: (row, col) => sheet.cells[cellKey(row, col)],
          })
        : null;
    },
    resolveSourceSheetId: (source) => (
      source.kind === "range" ? source.sheetId : undefined
    ),
  })?.durable ?? null;
}


function getBubbleRoleReference(
  role: ResolvedBubbleRoleDefinition | undefined,
): ChartRangeReference | undefined {
  const reference = role?.origin.kind === "range"
    ? role.origin.reference
    : role?.reference;
  if (!reference) return undefined;
  const { start, end } = reference.range;
  return start.row === end.row || start.col === end.col ? reference : undefined;
}


function bubbleSeriesNameToCore(
  definition: ResolvedBubbleSeriesDefinition,
  state: XlsxBridgeDocument,
): Pick<XlsxCoreChartSeriesRecord, "name" | "nameSource"> {
  if (definition.nameOrigin.kind === "literal") {
    return { name: definition.name };
  }
  if (definition.nameOrigin.kind === "cell") {
    return {
      nameSource: stateChartCellToCore(
        definition.nameOrigin.reference,
        state,
      ),
    };
  }
  if (
    definition.nameOrigin.kind !== "sourceLabel"
    || !definition.nameOrigin.reference
  ) {
    return {};
  }
  return {
    nameSource: stateChartCellToCore(
      definition.nameOrigin.reference,
      state,
    ),
  };
}


function stateBubbleChartToCore(
  object: ChartSheetObject,
  chart: ReturnType<typeof normalizeChartSpec>,
  state: XlsxBridgeDocument,
  warnings: WarningBag,
  sheetName: string,
): XlsxCoreChartRecord | undefined {
  const definition = resolveBubbleChartDefinitionForExport(chart, state);
  if (!definition || definition.series.length === 0) {
    warnings.add("charts", "An empty Bubble chart was not exported.", sheetName);
    return undefined;
  }

  const series: XlsxCoreChartSeriesRecord[] = [];
  let hasTransparencyWarning = false;
  for (const item of definition.series) {
    const combination = xlsxChartSeriesCombination("bubble", {
      ...item.presentation,
      ...(item.sourceIndex !== undefined ? { sourceIndex: item.sourceIndex } : {}),
    });
    if (!combination) {
      warnings.add(
        "charts",
        "A chart with an incompatible series type or axis assignment was not exported.",
        sheetName,
      );
      return undefined;
    }
    const xReference = getBubbleRoleReference(item.roles.x);
    if (!xReference) {
      warnings.add(
        "charts",
        "A Bubble chart series without an x-values range was not exported.",
        sheetName,
      );
      return undefined;
    }
    const yReference = getBubbleRoleReference(item.roles.y);
    if (!yReference) {
      warnings.add(
        "charts",
        "A Bubble chart series without a y-values range was not exported.",
        sheetName,
      );
      return undefined;
    }
    const sizeReference = getBubbleRoleReference(item.roles.size);
    if (!sizeReference) {
      warnings.add(
        "charts",
        "A Bubble chart series without a bubble-size range was not exported.",
        sheetName,
      );
      return undefined;
    }
    const legacyStyle = chart.seriesStyles?.[item.specIndex];
    const style = materializeChartColors(mergeChartSeriesStyles(
      legacyStyle,
      item.presentation.style,
      item.presentation.color,
    ), getChartSeriesColor(chart, {name: item.name, values: item.roles.y?.values ?? [],
      sourceIndex: item.sourceIndex, presentationIndex: item.specIndex}, item.specIndex), "bubble");
    hasTransparencyWarning ||= hasImplicitColorTransparency(style);
    series.push({
      ...bubbleSeriesNameToCore(item, state),
      valuesSource: stateChartRangeToCore(yReference, state),
      xValuesSource: stateChartRangeToCore(xReference, state),
      bubbleSizeSource: stateChartRangeToCore(sizeReference, state),
      ...(style ? { style } : {}),
    });
  }

  const source = chart.source?.kind === "range"
    ? {
        ...stateChartRangeToCore(chart.source, state),
        orientation: chart.source.orientation,
      }
    : undefined;
  const result = stateChartRecordToCore(
    object,
    chart,
    "bubble",
    source,
    series,
    state,
    warnings,
    sheetName,
  );
  if (hasTransparencyWarning) {
    warnings.add(
      "charts",
      "Chart transparency without an explicit component color is not represented by the supported XLSX chart model and was omitted during export.",
      sheetName,
    );
  }
  if (definition.categories.reference) {
    warnings.add(
      "charts",
      "Bubble category labels are not represented by the supported XLSX chart model and were omitted during export.",
      sheetName,
    );
  }
  return result;
}


export function stateChartsToCore(
  hostSheetId: string,
  state: XlsxBridgeDocument,
  warnings: WarningBag,
  pivotExportsById: ReadonlyMap<string, PreparedPivotExport>,
): XlsxCoreChartRecord[] {
  const hostSheet = state.sheets[hostSheetId];
  if (!hostSheet) return [];
  const objects = Object.values(state.sheetObjects ?? {})
    .filter((object): object is ChartSheetObject => (
      object.kind === "chart" && object.sheetId === hostSheetId
    ))
    .sort((left, right) => left.zIndex - right.zIndex || left.id.localeCompare(right.id));
  return objects.flatMap((object) => {
    const chart = normalizeChartSpec(object.chart);
    const chartType = chart.type ?? "column";
    if (chart.style?.palette?.length) {
      warnings.add("charts", "Current chart colors are exported as concrete RGB; custom chart palettes for future series and categories are not preserved.", hostSheet.name);
    }
    if (
      chartType !== "scatter"
      && chartType !== "bubble"
      && chart.axes?.primaryCategory?.axisType === "value"
    ) {
      warnings.add("charts", "A value category axis was normalized to a category axis.", hostSheet.name);
    }
    if (
      chartType !== "scatter"
      && chartType !== "bubble"
      && chart.axes?.primaryCategory?.axisType !== "date"
      && (
        chart.axes?.primaryCategory?.majorUnit !== undefined
        || chart.axes?.primaryCategory?.minorUnit !== undefined
      )
    ) {
      warnings.add("charts", "Category-axis units require a date axis and were not exported.", hostSheet.name);
    }
    if (chart.pivotChart || chart.source?.kind === "pivotTableResult") {
      if (!chart.pivotChart || chart.source?.kind !== "pivotTableResult") {
        warnings.add(
          "charts",
          "An ordinary chart over a PivotTable result is not exported as a PivotChart.",
          hostSheet.name,
        );
        return [];
      }
      const prepared = pivotExportsById.get(chart.source.pivotTableId);
      const pivotSheetIndex = prepared
        ? state.sheetOrder.indexOf(prepared.pivotTable.sheetId)
        : -1;
      if (!prepared || !prepared.semanticExportSupported || pivotSheetIndex < 0) {
        warnings.add(
          "charts",
          "A PivotChart whose PivotTable could not be exported semantically was not exported.",
          hostSheet.name,
        );
        return [];
      }
      if (chartType === "scatter" || chartType === "bubble") {
        warnings.add("charts", "Scatter and Bubble PivotCharts are not supported by Excel and were not exported.", hostSheet.name);
        return [];
      }
      const resolved = resolvePivotChartData(chart.source, {
        sourceFields: prepared.resolvedSource.fields,
        result: prepared.result,
        layout: prepared.layout,
        region: createPivotGeneratedRegion(
          prepared.pivotTable.sheetId,
          prepared.pivotTable.anchor,
          prepared.layout,
        ),
      }, numberBackend);
      if (!resolved || resolved.series.length === 0) {
        warnings.add("charts", "An empty PivotChart was not exported.", hostSheet.name);
        return [];
      }
      const pivotResolvedSeries = chartType === "pie"
        ? resolved.series.slice(0, 1)
        : resolved.series;
      if (chartType === "pie" && resolved.series.length > 1) {
        warnings.add(
          "charts",
          "A Pie chart with multiple series was exported using only its first series; Pie charts are single-series.",
          hostSheet.name,
        );
      }
      const firstValueCells = resolved.series[0]?.valueCells ?? [];
      if (firstValueCells.length !== resolved.categories.length) {
        warnings.add("charts", "A PivotChart with non-rectangular data was not exported.", hostSheet.name);
        return [];
      }
      const categoryCells = prepared.pivotTable.definition.rowFieldIds.length > 0
        ? firstValueCells.map((cell) => ({
            row: cell.row,
            col: prepared.pivotTable.anchor.col + prepared.layout.rowHeaderColumnCount - 1,
          }))
        : firstValueCells.map((cell) => ({
            row: prepared.pivotTable.anchor.row + prepared.layout.headerRowCount - 1,
            col: cell.col,
          }));
      const categorySource = chartCellsToCoreRange(categoryCells, pivotSheetIndex);
      if (!categorySource) {
        warnings.add("charts", "A PivotChart with non-contiguous category labels was not exported.", hostSheet.name);
        return [];
      }
      const series: XlsxCoreChartSeriesRecord[] = [];
      for (const [index, resolvedSeries] of pivotResolvedSeries.entries()) {
        const semanticSpecIndex = resolvedSeries.semanticKey
          ? chart.series?.findIndex((candidate) => (
              candidate.semanticKey === resolvedSeries.semanticKey
            )) ?? -1
          : -1;
        const legacySpecIndex = semanticSpecIndex < 0
          ? chart.series?.findIndex((candidate) => (
              candidate.semanticKey === undefined
              && candidate.sourceIndex === index
            )) ?? -1
          : -1;
        const presentationIndex = semanticSpecIndex >= 0
          ? semanticSpecIndex
          : legacySpecIndex >= 0 ? legacySpecIndex : index;
        const spec = chart.series?.[presentationIndex];
        const combination = xlsxChartSeriesCombination(chartType, spec ?? { sourceIndex: index });
        const valuesSource = chartCellsToCoreRange(
          resolvedSeries.valueCells ?? [],
          pivotSheetIndex,
        );
        if (
          !combination
          || combination.type === "scatter"
          || combination.type === "bubble"
          || !valuesSource
        ) {
          warnings.add(
            "charts",
            "A PivotChart with an incompatible series or non-contiguous values was not exported.",
            hostSheet.name,
          );
          return [];
        }
        const style = materializeChartColors(mergeChartSeriesStyles(
          chart.seriesStyles?.[presentationIndex],
          spec?.style,
          spec?.color,
        ), getChartSeriesColor(chart, resolvedSeries, index), combination.type);
        series.push({
          ...(combination.axisGroup === "secondary" ? { axisGroup: "secondary" } : {}),
          ...(combination.type !== chartType ? { chartType: combination.type } : {}),
          name: spec?.name ?? resolvedSeries.name,
          categorySource,
          valuesSource,
          ...(style ? { style } : {}),
        });
      }
      if (
        series.some((candidate) => candidate.axisGroup === "secondary")
        && !series.some((candidate) => candidate.axisGroup !== "secondary")
      ) {
        warnings.add(
          "charts",
          "A PivotChart with only secondary-axis series was normalized to the primary axes during export.",
          hostSheet.name,
        );
        series.forEach((candidate, index) => {
          const { axisGroup: _axisGroup, ...primaryCandidate } = candidate;
          series[index] = primaryCandidate;
        });
      }
      const region = createPivotGeneratedRegion(
        prepared.pivotTable.sheetId,
        prepared.pivotTable.anchor,
        prepared.layout,
      );
      return [stateChartRecordToCore(
        object,
        chart,
        chartType,
        {
          sheetIndex: pivotSheetIndex,
          range: region.range,
          orientation: chart.source.orientation,
        },
        series,
        state,
        warnings,
        hostSheet.name,
        {
          sheetIndex: pivotSheetIndex,
          pivotTableName: prepared.pivotTable.name,
          formatId: 0,
        },
      )];
    }
    if (chartType === "bubble") {
      const result = stateBubbleChartToCore(
        object,
        chart,
        state,
        warnings,
        hostSheet.name,
      );
      return result ? [result] : [];
    }
    const rangeSource = chart.source?.kind === "range" ? chart.source : undefined;
    if (!rangeSource && (!chart.series?.length || chart.series.some(series => !series.valuesSource))) {
      warnings.add(
        "charts",
        "Charts require an ordinary range source or explicit value ranges for every series to be exported.",
        hostSheet.name,
      );
      return [];
    }
    const sourceSheet = rangeSource ? state.sheets[rangeSource.sheetId] : undefined;
    const sourceSheetIndex = rangeSource ? state.sheetOrder.indexOf(rangeSource.sheetId) : -1;
    if (rangeSource && (!sourceSheet || sourceSheetIndex < 0)) {
      throw new XlsxWorkbookFormatError("invalid-file", "A chart source targets a missing worksheet.");
    }
    const resolved = rangeSource && sourceSheet ? resolveRangeChartData(rangeSource, {
      getCellData: (row, col) => sourceSheet.cells[cellKey(row, col)],
    }) : undefined;
    if (rangeSource && (!resolved?.mapping || resolved.series.length === 0)) {
      warnings.add("charts", "A chart with an empty source range was not exported.", hostSheet.name);
      return [];
    }
    const mapping = resolved?.mapping;
    const inferredCategory = mapping?.hasCategoryLabels
      ? chartCellsToCoreRange(
          mapping.categoryLabels.flatMap((label) => label.cell ? [label.cell] : []),
          sourceSheetIndex,
        )
      : undefined;
    const categorySource = chart.categorySource
      ? stateChartRangeToCore(chart.categorySource, state)
      : inferredCategory;
    const configuredSpecs: readonly ChartSeriesSpec[] = chart.series
      ?? (resolved?.series ?? []).map((_, index) => ({ sourceIndex: index }));
    const specs = chartType === "pie"
      ? configuredSpecs.slice(0, 1)
      : configuredSpecs;
    if (chartType === "pie" && configuredSpecs.length > 1) {
      warnings.add(
        "charts",
        "A Pie chart with multiple series was exported using only its first series; Pie charts are single-series.",
        hostSheet.name,
      );
    }
    const combinations = specs.map((spec) => xlsxChartSeriesCombination(chartType, spec));
    if (combinations.some((combination) => !combination)) {
      warnings.add(
        "charts",
        "A chart with an incompatible series type or axis assignment was not exported.",
        hostSheet.name,
      );
      return [];
    }
    const hasScatterCategoryFallback = specs.some((spec, index) => (
      combinations[index]?.type === "scatter" && !spec.xValuesSource
    ));
    const fallbackCategoryCellsAreNumeric = chart.categorySource
      ? areChartCellsNumeric(
          state,
          chart.categorySource.sheetId,
          chartRangeCells(chart.categorySource),
        )
      : rangeSource && mapping ? areChartCellsNumeric(
          state,
          rangeSource.sheetId,
          mapping.categoryLabels.flatMap((label) => label.cell ? [label.cell] : []),
        ) : true;
    if (
      hasScatterCategoryFallback
      && categorySource
      && !fallbackCategoryCellsAreNumeric
    ) {
      warnings.add(
        "charts",
        "A Scatter chart with non-numeric fallback categories was not exported because XLSX requires numeric x-values.",
        hostSheet.name,
      );
      return [];
    }
    if (
      combinations.some((combination) => combination?.axisGroup === "secondary")
      && !combinations.some((combination) => combination?.axisGroup === "primary")
    ) {
      warnings.add(
        "charts",
        "A chart with only secondary-axis series was normalized to the primary axes during export.",
        hostSheet.name,
      );
      combinations.forEach((combination) => {
        if (combination) combination.axisGroup = "primary";
      });
    }
    for (const axisGroup of ["primary", "secondary"] as const) {
      const groupTypes = combinations.flatMap((combination) => (
        combination?.axisGroup === axisGroup ? [combination.type] : []
      ));
      const numericTypes = groupTypes.filter((type) => type === "scatter" || type === "bubble");
      if (numericTypes.length > 0 && numericTypes.length !== groupTypes.length) {
        warnings.add(
          "charts",
          "Scatter and categorical series cannot share one XLSX axis group; the chart was not exported.",
          hostSheet.name,
        );
        return [];
      }
    }
    const series: XlsxCoreChartSeriesRecord[] = [];
    for (let index = 0; index < specs.length; index += 1) {
      const spec = specs[index]!;
      const combination = combinations[index]!;
      let sourceIndex = spec.sourceIndex ?? index;
      if (spec.sourceLine) {
        const identity = rangeSource ? chartSourceLineIdentity(spec.sourceLine, rangeSource.orientation) : undefined;
        sourceIndex = identity && rangeSource ? mapping?.valueCells.findIndex(cells =>
          chartSourceLineMatchesPoints(identity, cells.map(cell => ({...cell, sheetId: rangeSource.sheetId})))) ?? -1 : -1;
      }
      if (sourceIndex < 0) {
        warnings.add("charts", "An unresolved chart source line was not exported.", hostSheet.name);
        continue;
      }
      const valuesSource = spec.valuesSource
        ? stateChartRangeToCore(spec.valuesSource, state)
        : chartCellsToCoreRange(
            mapping?.valueCells[sourceIndex] ?? [],
            sourceSheetIndex,
          );
      const xValuesSource = combination.type === "scatter"
        ? spec.xValuesSource
          ? stateChartRangeToCore(spec.xValuesSource, state)
          : categorySource
        : undefined;
      if (
        !valuesSource
        || (combination.type === "scatter" && !xValuesSource)
      ) {
        warnings.add("charts", "A chart series with non-contiguous data was not exported.", hostSheet.name);
        return [];
      }
      const shouldInferName = !spec.name && !spec.nameSource && !spec.valuesSource;
      const inferredNameSource = shouldInferName && mapping?.hasSeriesLabels
        ? mapping.seriesLabels[sourceIndex]?.cell
        : undefined;
      const nameSource = spec.nameSource
        ? stateChartCellToCore(spec.nameSource, state)
        : inferredNameSource
          ? { sheetIndex: sourceSheetIndex, ...inferredNameSource }
          : undefined;
      const inferredName = shouldInferName
        ? resolved?.series[sourceIndex]?.name
        : undefined;
      const style = materializeChartColors(mergeChartSeriesStyles(
        chart.seriesStyles?.[index],
        spec.style,
        spec.color,
      ), getChartSeriesColor(chart, {...resolved?.series[sourceIndex], name: inferredName ?? spec.name ?? "", values: resolved?.series[sourceIndex]?.values ?? [],
        sourceIndex, presentationIndex: index}, index), combination.type);
      if (hasImplicitColorTransparency(style)) {
        warnings.add(
          "charts",
          "Chart transparency without an explicit component color is not represented by the supported XLSX chart model and was omitted during export.",
          hostSheet.name,
        );
      }
      series.push({
        ...(combination.axisGroup === "secondary" ? { axisGroup: "secondary" } : {}),
        ...(combination.type !== chartType ? { chartType: combination.type } : {}),
        ...(spec.name ? { name: spec.name } : !nameSource && inferredName ? { name: inferredName } : {}),
        ...(nameSource ? { nameSource } : {}),
        ...(
          combination.type !== "scatter"
          && categorySource
            ? { categorySource }
            : {}
        ),
        valuesSource,
        ...(xValuesSource ? { xValuesSource } : {}),
        ...(style ? { style } : {}),
      });
    }
    if (series.length === 0) {
      warnings.add("charts", "An empty chart was not exported.", hostSheet.name);
      return [];
    }
    return [stateChartRecordToCore(
      object,
      chart,
      chartType,
      rangeSource ? {
        ...stateChartRangeToCore(rangeSource, state),
        orientation: rangeSource.orientation,
      } : undefined,
      series,
      state,
      warnings,
      hostSheet.name,
    )];
  });
}


export function stateImagesToCore(
  hostSheetId: string,
  state: XlsxBridgeDocument,
): XlsxCoreImageRecord[] {
  return Object.values(state.sheetObjects ?? {})
    .filter((object): object is ImageSheetObject => (
      object.kind === "image" && object.sheetId === hostSheetId
    ))
    .sort((left, right) => left.zIndex - right.zIndex || left.id.localeCompare(right.id))
    .map((object) => {
      const data = decodeBase64(object.image.data);
      if (!data) {
        throw new XlsxWorkbookFormatError(
          "invalid-file",
          `Image ${JSON.stringify(object.name)} has an invalid base64 payload.`,
        );
      }
      return {
        name: object.name,
        zIndex: object.zIndex,
        anchor: {
          row: object.anchor.cell.row,
          col: object.anchor.cell.col,
          offsetX: object.anchor.offsetX,
          offsetY: object.anchor.offsetY,
          width: object.anchor.width,
          height: object.anchor.height,
        },
        contentType: object.image.contentType,
        data,
        ...(object.image.description ? { description: object.image.description } : {}),
        ...(object.image.title ? { title: object.image.title } : {}),
      };
    });
}
