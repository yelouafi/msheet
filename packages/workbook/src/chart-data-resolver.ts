import { normalizeBounds, type RectBounds } from "@msheet/core/bounds";
import { colToLetter } from "@msheet/core/cell-address";
import { isNumericValue, numericToApproxNumber } from "@msheet/core/numeric";
import type {
  CellCoord,
  CellData,
  CellRange,
  ChartCellReference,
  ChartDataSource,
  ChartRangeReference,
  ChartSourceOrientation,
  ResolvedChartData,
  ResolvedChartLabel,
  ResolvedChartSeries,
} from "@msheet/core/types";

type RangeChartDataSource = Extract<ChartDataSource, { kind: "range" }>;

export interface ResolveRangeChartDataOptions {
  getCellData(row: number, col: number): CellData | undefined;
}

interface ChartDataLayout {
  categoryLabelCells: readonly (CellCoord | null)[];
  categoryLabelFallbacks: readonly string[];
  firstValueCol: number;
  firstValueRow: number;
  hasCategoryLabels: boolean;
  hasSeriesLabels: boolean;
  orientation: ChartSourceOrientation;
  seriesLabelCells: readonly (CellCoord | null)[];
  seriesLabelFallbacks: readonly string[];
  valueColCount: number;
  valueRowCount: number;
}

export function resolveRangeChartData(
  source: RangeChartDataSource,
  options: ResolveRangeChartDataOptions,
): ResolvedChartData | null {
  const bounds = normalizeBounds(source.range);
  const rowCount = bounds.bottomRight.row - bounds.topLeft.row + 1;
  const colCount = bounds.bottomRight.col - bounds.topLeft.col + 1;
  if (rowCount <= 0 || colCount <= 0) return null;

  const layout = source.orientation === "rows"
    ? createRowsChartDataLayout(boundsToRange(bounds), rowCount, colCount)
    : createColumnsChartDataLayout(boundsToRange(bounds), rowCount, colCount);
  const categoryLabels = layout.categoryLabelCells.map((cell, index) => (
    resolveChartLabel(cell, layout.categoryLabelFallbacks[index] ?? `${index + 1}`, options)
  ));
  const seriesLabels = uniquifyLabels(layout.seriesLabelCells.map((cell, index) => (
    resolveChartLabel(cell, layout.seriesLabelFallbacks[index] ?? `Series ${index + 1}`, options)
  )));
  const series = seriesLabels.map((label, seriesIndex): ResolvedChartSeries => {
    const valueCells = getSeriesValueCells(layout, seriesIndex);
    return {
      label,
      name: label.text,
      sourceIndex: seriesIndex,
      valueCells,
      values: valueCells.map((cell) => getChartCellNumericValue(cell, options)),
    };
  });

  return {
    categories: categoryLabels.map((label) => label.text),
    categoryLabels,
    mapping: {
      categoryLabels,
      hasCategoryLabels: layout.hasCategoryLabels,
      hasSeriesLabels: layout.hasSeriesLabels,
      orientation: layout.orientation,
      seriesLabels,
      valueCells: series.map((item) => item.valueCells ?? []),
      valueRange: {
        start: { row: layout.firstValueRow, col: layout.firstValueCol },
        end: {
          row: layout.firstValueRow + layout.valueRowCount - 1,
          col: layout.firstValueCol + layout.valueColCount - 1,
        },
      },
    },
    source,
    series,
  };
}

export function resolveChartRangeLabels(
  reference: ChartRangeReference,
  options: ResolveRangeChartDataOptions,
): ResolvedChartLabel[] | null {
  const bounds = normalizeBounds(reference.range);
  const rowCount = bounds.bottomRight.row - bounds.topLeft.row + 1;
  const colCount = bounds.bottomRight.col - bounds.topLeft.col + 1;
  if (rowCount > 1 && colCount > 1) return null;

  const count = Math.max(rowCount, colCount);
  return Array.from({ length: count }, (_, index) => {
    const cell = rowCount > 1
      ? { row: bounds.topLeft.row + index, col: bounds.topLeft.col }
      : { row: bounds.topLeft.row, col: bounds.topLeft.col + index };
    return resolveChartLabel(cell, `${index + 1}`, options);
  });
}

export function resolveChartCellLabel(
  reference: ChartCellReference,
  fallback: string,
  options: ResolveRangeChartDataOptions,
): ResolvedChartLabel {
  return resolveChartLabel(reference.cell, fallback, options);
}

export function resolveChartRangeValues(
  reference: ChartRangeReference,
  options: ResolveRangeChartDataOptions,
): Pick<ResolvedChartSeries, "valueCells" | "values"> | null {
  const bounds = normalizeBounds(reference.range);
  const rowCount = bounds.bottomRight.row - bounds.topLeft.row + 1;
  const colCount = bounds.bottomRight.col - bounds.topLeft.col + 1;
  if (rowCount > 1 && colCount > 1) return null;

  const count = Math.max(rowCount, colCount);
  const valueCells = Array.from({ length: count }, (_, index): CellCoord => (
    rowCount > 1
      ? { row: bounds.topLeft.row + index, col: bounds.topLeft.col }
      : { row: bounds.topLeft.row, col: bounds.topLeft.col + index }
  ));
  return {
    valueCells,
    values: valueCells.map((cell) => getChartCellNumericValue(cell, options)),
  };
}

function createColumnsChartDataLayout(
  range: CellRange,
  rowCount: number,
  colCount: number,
): ChartDataLayout {
  const hasSeriesLabels = rowCount > 1;
  const hasCategoryLabels = colCount > 1 && rowCount > 1;
  const firstValueRow = range.start.row + (hasSeriesLabels ? 1 : 0);
  const firstValueCol = range.start.col + (hasCategoryLabels ? 1 : 0);
  const valueRowCount = Math.max(1, range.end.row - firstValueRow + 1);
  const valueColCount = Math.max(1, range.end.col - firstValueCol + 1);

  return {
    categoryLabelCells: Array.from({ length: valueRowCount }, (_, index) => (
      hasCategoryLabels ? { row: firstValueRow + index, col: range.start.col } : null
    )),
    categoryLabelFallbacks: Array.from({ length: valueRowCount }, (_, index) => `${index + 1}`),
    firstValueCol,
    firstValueRow,
    hasCategoryLabels,
    hasSeriesLabels,
    orientation: "columns",
    seriesLabelCells: Array.from({ length: valueColCount }, (_, index) => (
      hasSeriesLabels ? { row: range.start.row, col: firstValueCol + index } : null
    )),
    seriesLabelFallbacks: Array.from({ length: valueColCount }, (_, index) => (
      hasSeriesLabels ? `Series ${index + 1}` : `Series ${colToLetter(firstValueCol + index)}`
    )),
    valueColCount,
    valueRowCount,
  };
}

function createRowsChartDataLayout(
  range: CellRange,
  rowCount: number,
  colCount: number,
): ChartDataLayout {
  const hasSeriesLabels = colCount > 1;
  const hasCategoryLabels = rowCount > 1 && colCount > 1;
  const firstValueRow = range.start.row + (hasCategoryLabels ? 1 : 0);
  const firstValueCol = range.start.col + (hasSeriesLabels ? 1 : 0);
  const valueRowCount = Math.max(1, range.end.row - firstValueRow + 1);
  const valueColCount = Math.max(1, range.end.col - firstValueCol + 1);

  return {
    categoryLabelCells: Array.from({ length: valueColCount }, (_, index) => (
      hasCategoryLabels ? { row: range.start.row, col: firstValueCol + index } : null
    )),
    categoryLabelFallbacks: Array.from({ length: valueColCount }, (_, index) => `${index + 1}`),
    firstValueCol,
    firstValueRow,
    hasCategoryLabels,
    hasSeriesLabels,
    orientation: "rows",
    seriesLabelCells: Array.from({ length: valueRowCount }, (_, index) => (
      hasSeriesLabels ? { row: firstValueRow + index, col: range.start.col } : null
    )),
    seriesLabelFallbacks: Array.from({ length: valueRowCount }, (_, index) => `Series ${index + 1}`),
    valueColCount,
    valueRowCount,
  };
}

function getSeriesValueCells(layout: ChartDataLayout, seriesIndex: number): CellCoord[] {
  if (layout.orientation === "rows") {
    const row = layout.firstValueRow + seriesIndex;
    return Array.from({ length: layout.valueColCount }, (_, categoryIndex) => ({
      row,
      col: layout.firstValueCol + categoryIndex,
    }));
  }

  const col = layout.firstValueCol + seriesIndex;
  return Array.from({ length: layout.valueRowCount }, (_, categoryIndex) => ({
    row: layout.firstValueRow + categoryIndex,
    col,
  }));
}

function resolveChartLabel(
  cell: CellCoord | null,
  fallback: string,
  options: ResolveRangeChartDataOptions,
): ResolvedChartLabel {
  const rawText = cell ? getChartCellLabelText(options.getCellData(cell.row, cell.col)) : null;
  return rawText
    ? {
        cell: cell ?? undefined,
        fallback,
        kind: "cell",
        rawText,
        text: rawText,
      }
    : {
        cell: cell ?? undefined,
        fallback,
        kind: "fallback",
        text: fallback,
      };
}

function uniquifyLabels(labels: readonly ResolvedChartLabel[]): ResolvedChartLabel[] {
  const counts = new Map<string, number>();
  return labels.map((label) => {
    const baseText = label.text.trim() || label.fallback;
    const count = (counts.get(baseText) ?? 0) + 1;
    counts.set(baseText, count);
    return count === 1
      ? label
      : { ...label, text: `${baseText} ${count}` };
  });
}

function getChartCellLabelText(cell: CellData | undefined): string | null {
  if (!cell) return null;
  if (typeof cell.value === "string" && cell.value.trim()) return cell.value.trim();
  if (typeof cell.value === "boolean") return cell.value ? "TRUE" : "FALSE";
  if (isNumericValue(cell.value)) return String(numericToApproxNumber(cell.value));
  if (cell.input.trim()) return cell.input.trim();
  return null;
}

function getChartCellNumericValue(
  cell: CellCoord,
  options: ResolveRangeChartDataOptions,
): number | null {
  const value = options.getCellData(cell.row, cell.col)?.value;
  if (isNumericValue(value)) return numericToApproxNumber(value);
  return null;
}

function boundsToRange(bounds: RectBounds): CellRange {
  return {
    start: { ...bounds.topLeft },
    end: { ...bounds.bottomRight },
  };
}
