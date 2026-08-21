import { normalizeBounds } from "@msheet/core/bounds";
import { colToLetter } from "@msheet/core/cell-address";
import { isNumericValue, numericToApproxNumber } from "@msheet/core/numeric";
import type {
  CellCoord,
  CellData,
  ChartCellReference,
  ChartDataSource,
  ChartRangeReference,
  ChartSeriesSpec,
  ChartSheetObjectSpec,
  ChartSourceOrientation,
  NamedRange,
  ResolvedChartData,
  ResolvedChartLabel,
  ResolvedChartSeries,
  SpreadsheetTable,
} from "@msheet/core/types";

type RangeChartDataSource = Extract<ChartDataSource, { kind: "range" }>;
type TableChartDataSource = Extract<ChartDataSource, { kind: "table" }>;
type NamedRangeChartDataSource = Extract<ChartDataSource, { kind: "namedRange" }>;
type PivotTableResultChartDataSource = Extract<
  ChartDataSource,
  { kind: "pivotTableResult" }
>;

export interface ResolveRangeChartDataOptions {
  getCellData(row: number, col: number): CellData | undefined;
  includeColumn?(col: number): boolean;
  includeRow?(row: number): boolean;
}

interface ChartDataLayout {
  categoryLabelCells: readonly (CellCoord | null)[];
  categoryLabelFallbacks: readonly string[];
  hasCategoryLabels: boolean;
  hasSeriesLabels: boolean;
  orientation: ChartSourceOrientation;
  seriesLabelCells: readonly (CellCoord | null)[];
  seriesLabelFallbacks: readonly string[];
  valueCells: readonly (readonly CellCoord[])[];
  valueRange: { start: CellCoord; end: CellCoord };
}

interface ChartDataLayoutOptions {
  hasHeaderRow?: boolean;
}

export function resolveRangeChartData(
  source: RangeChartDataSource,
  options: ResolveRangeChartDataOptions,
): ResolvedChartData | null {
  const bounds = normalizeBounds(source.range);
  const rows = createCellRows(
    bounds.topLeft.row,
    bounds.bottomRight.row,
    createIncludedColumns(bounds.topLeft.col, bounds.bottomRight.col, options),
    options,
  );
  return resolveCellMatrixChartData(source, rows, options);
}

export function resolveTableChartData(
  source: TableChartDataSource,
  table: SpreadsheetTable,
  options: ResolveRangeChartDataOptions,
): ResolvedChartData | null {
  if (source.tableId !== table.id) return null;
  const bounds = normalizeBounds(table.range);
  const endRow = table.showTotals && !source.includeTotals
    ? bounds.bottomRight.row - 1
    : bounds.bottomRight.row;
  if (endRow < bounds.topLeft.row || (table.hasHeaders && endRow === bounds.topLeft.row)) {
    return null;
  }

  const columnById = new Map(table.columns.map((column) => [column.id, column]));
  const selectedColumns = source.columnIds
    ? source.columnIds.flatMap((columnId) => {
        const column = columnById.get(columnId);
        return column ? [column] : [];
      })
    : [...table.columns].sort((left, right) => left.index - right.index);
  const columns = selectedColumns
    .map((column) => bounds.topLeft.col + column.index)
    .filter((col) => options.includeColumn?.(col) ?? true);
  const rows = createCellRows(bounds.topLeft.row, endRow, columns, options);
  return resolveCellMatrixChartData(source, rows, options, {
    hasHeaderRow: table.hasHeaders,
  });
}

export function resolveNamedRangeChartData(
  source: NamedRangeChartDataSource,
  namedRange: NamedRange,
  options: ResolveRangeChartDataOptions,
): ResolvedChartData | null {
  const bounds = normalizeBounds(namedRange);
  const rows = createCellRows(
    bounds.topLeft.row,
    bounds.bottomRight.row,
    createIncludedColumns(bounds.topLeft.col, bounds.bottomRight.col, options),
    options,
  );
  return resolveCellMatrixChartData(source, rows, options);
}

export function resolvePivotTableResultChartData(
  source: PivotTableResultChartDataSource,
  range: { start: CellCoord; end: CellCoord },
  options: ResolveRangeChartDataOptions,
): ResolvedChartData | null {
  const bounds = normalizeBounds(range);
  const rows = createCellRows(
    bounds.topLeft.row,
    bounds.bottomRight.row,
    createIncludedColumns(bounds.topLeft.col, bounds.bottomRight.col, options),
    options,
  );
  return resolveCellMatrixChartData(source, rows, options);
}

export function resolveChartRangeLabels(
  reference: ChartRangeReference,
  options: ResolveRangeChartDataOptions,
  includedIndexes?: readonly number[],
): ResolvedChartLabel[] | null {
  const cells = createChartRangeCells(reference);
  if (!cells) return null;
  const includedIndexSet = includedIndexes === undefined
    ? undefined
    : new Set(includedIndexes);
  const includedCells = cells.filter((cell, index) => (
    includedIndexSet
      ? includedIndexSet.has(index)
      : isChartRangeCellIncluded(cell, options)
  ));
  return includedCells.map((cell, index) => (
    resolveChartLabel(cell, `${index + 1}`, options)
  ));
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
  includedIndexes?: readonly number[],
): Pick<ResolvedChartSeries, "valueCells" | "values"> | null {
  const cells = createChartRangeCells(reference);
  if (!cells) return null;
  const includedIndexSet = includedIndexes === undefined
    ? undefined
    : new Set(includedIndexes);
  const valueCells = cells.filter((cell, index) => (
    includedIndexSet
      ? includedIndexSet.has(index)
      : isChartRangeCellIncluded(cell, options)
  ));
  return {
    valueCells,
    values: valueCells.map((cell) => getChartCellNumericValue(cell, options)),
  };
}

/**
 * Resolve the logical positions retained by a one-dimensional chart range.
 * Related ranges can reuse this mask even when their worksheet coordinates
 * differ, preserving positional X/Y/size/category alignment.
 */
export function resolveChartRangeIncludedIndexes(
  reference: ChartRangeReference,
  options: ResolveRangeChartDataOptions,
): number[] | null {
  const cells = createChartRangeCells(reference);
  if (!cells) return null;
  return resolveChartCellsIncludedIndexes(cells, options);
}

export function resolveChartCellsIncludedIndexes(
  cells: readonly CellCoord[],
  options: ResolveRangeChartDataOptions,
): number[] {
  return cells.flatMap((cell, index) => (
    isChartRangeCellIncluded(cell, options) ? [index] : []
  ));
}

function createChartRangeCells(
  reference: ChartRangeReference,
): CellCoord[] | null {
  const bounds = normalizeBounds(reference.range);
  const rowCount = bounds.bottomRight.row - bounds.topLeft.row + 1;
  const colCount = bounds.bottomRight.col - bounds.topLeft.col + 1;
  if (rowCount > 1 && colCount > 1) return null;

  return Array.from({ length: Math.max(rowCount, colCount) }, (_, index): CellCoord => (
    rowCount > 1
      ? { row: bounds.topLeft.row + index, col: bounds.topLeft.col }
      : { row: bounds.topLeft.row, col: bounds.topLeft.col + index }
  ));
}

function isChartRangeCellIncluded(
  cell: CellCoord,
  options: ResolveRangeChartDataOptions,
): boolean {
  return (options.includeColumn?.(cell.col) ?? true)
    && (options.includeRow?.(cell.row) ?? true);
}

/**
 * Resolve the common `label | X | Y | size` layout as one Bubble series,
 * including its transposed row-oriented form. Presentation-only series
 * configuration is allowed, while explicit data mappings and
 * reordered/removed series take precedence over inference.
 */
export function inferBubbleChartSeriesFromColumns(
  chart: ChartSheetObjectSpec,
  data: ResolvedChartData,
  sourceSeries: readonly ResolvedChartSeries[] = data.series,
): ResolvedChartSeries[] | null {
  if (
    chart.type !== "bubble"
    || chart.pivotChart
    || data.source.kind !== "range"
    || data.mapping?.orientation !== data.source.orientation
    || sourceSeries.length !== 3
    || !hasImplicitBubbleSeriesConfiguration(chart.series)
  ) {
    return null;
  }

  const [xSeries, ySeries, sizeSeries] = sourceSeries;
  if (
    !xSeries
    || !ySeries
    || !sizeSeries
    || !areAlignedBubbleRoleCells(
      [xSeries.valueCells, ySeries.valueCells, sizeSeries.valueCells],
      data.source.orientation,
    )
  ) {
    return null;
  }

  return [{
    ...ySeries,
    bubbleSizeCells: sizeSeries.valueCells?.map((cell) => ({ ...cell })),
    bubbleSizes: [...sizeSeries.values],
    xValueCells: xSeries.valueCells?.map((cell) => ({ ...cell })),
    xValues: [...xSeries.values],
  }];
}

function hasImplicitBubbleSeriesConfiguration(
  series: readonly ChartSeriesSpec[] | undefined,
): boolean {
  if (!series) return true;
  return series.length === 3 && series.every((item, index) => (
    item.sourceIndex === index
    && !item.valuesSource
    && !item.xValuesSource
    && !item.bubbleSizeSource
  ));
}

// Hidden/filtered rows or hidden columns can leave gaps. Bubble roles only
// require the same position on the source's varying axis; positions need not
// be consecutive.
function areAlignedBubbleRoleCells(
  seriesCells: readonly (readonly CellCoord[] | undefined)[],
  orientation: ChartSourceOrientation,
): boolean {
  const [first, ...rest] = seriesCells;
  if (!first || first.length === 0 || rest.some((cells) => cells?.length !== first.length)) {
    return false;
  }

  return seriesCells.every((cells) => cells?.every((cell, index) => (
    orientation === "columns"
      ? cell.col === cells[0]?.col && cell.row === first[index]?.row
      : cell.row === cells[0]?.row && cell.col === first[index]?.col
  )) ?? false);
}

function resolveCellMatrixChartData(
  source: ChartDataSource,
  cellRows: readonly (readonly CellCoord[])[],
  options: ResolveRangeChartDataOptions,
  layoutOptions: ChartDataLayoutOptions = {},
): ResolvedChartData | null {
  const rowCount = cellRows.length;
  const colCount = cellRows[0]?.length ?? 0;
  if (rowCount <= 0 || colCount <= 0 || cellRows.some((row) => row.length !== colCount)) {
    return null;
  }

  const layout = source.orientation === "rows"
    ? createRowsChartDataLayout(cellRows, layoutOptions)
    : createColumnsChartDataLayout(cellRows, layoutOptions);
  const categoryLabels = layout.categoryLabelCells.map((cell, index) => (
    resolveChartLabel(cell, layout.categoryLabelFallbacks[index] ?? `${index + 1}`, options)
  ));
  const seriesLabels = uniquifyLabels(layout.seriesLabelCells.map((cell, index) => (
    resolveChartLabel(cell, layout.seriesLabelFallbacks[index] ?? `Series ${index + 1}`, options)
  )));
  const series = seriesLabels.map((label, seriesIndex): ResolvedChartSeries => {
    const valueCells = layout.valueCells[seriesIndex]?.map((cell) => ({ ...cell })) ?? [];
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
        start: { ...layout.valueRange.start },
        end: { ...layout.valueRange.end },
      },
    },
    source,
    series,
  };
}

function createColumnsChartDataLayout(
  cellRows: readonly (readonly CellCoord[])[],
  options: ChartDataLayoutOptions,
): ChartDataLayout {
  const rowCount = cellRows.length;
  const colCount = cellRows[0]?.length ?? 0;
  const hasSeriesLabels = options.hasHeaderRow ?? rowCount > 1;
  const hasCategoryLabels = options.hasHeaderRow === false
    ? colCount > 1
    : colCount > 1 && rowCount > 1;
  const firstValueRow = hasSeriesLabels ? 1 : 0;
  const firstValueCol = hasCategoryLabels ? 1 : 0;
  const valueRowCount = Math.max(1, rowCount - firstValueRow);
  const valueColCount = Math.max(1, colCount - firstValueCol);
  const valueCells = Array.from({ length: valueColCount }, (_, seriesIndex) => (
    Array.from({ length: valueRowCount }, (_, categoryIndex) => (
      cellRows[firstValueRow + categoryIndex]?.[firstValueCol + seriesIndex]
    )).filter((cell): cell is CellCoord => !!cell)
  ));

  return {
    categoryLabelCells: Array.from({ length: valueRowCount }, (_, index) => (
      hasCategoryLabels ? cellRows[firstValueRow + index]?.[0] ?? null : null
    )),
    categoryLabelFallbacks: Array.from({ length: valueRowCount }, (_, index) => `${index + 1}`),
    hasCategoryLabels,
    hasSeriesLabels,
    orientation: "columns",
    seriesLabelCells: Array.from({ length: valueColCount }, (_, index) => (
      hasSeriesLabels ? cellRows[0]?.[firstValueCol + index] ?? null : null
    )),
    seriesLabelFallbacks: Array.from({ length: valueColCount }, (_, index) => {
      if (hasSeriesLabels) return `Series ${index + 1}`;
      const cell = cellRows[firstValueRow]?.[firstValueCol + index];
      return cell ? `Series ${colToLetter(cell.col)}` : `Series ${index + 1}`;
    }),
    valueCells,
    valueRange: getCellEnvelope(valueCells.flat()),
  };
}

function createRowsChartDataLayout(
  cellRows: readonly (readonly CellCoord[])[],
  options: ChartDataLayoutOptions,
): ChartDataLayout {
  const rowCount = cellRows.length;
  const colCount = cellRows[0]?.length ?? 0;
  const hasSeriesLabels = colCount > 1;
  const hasCategoryLabels = options.hasHeaderRow === false
    ? false
    : rowCount > 1 && colCount > 1;
  const firstValueRow = hasCategoryLabels ? 1 : 0;
  const firstValueCol = hasSeriesLabels ? 1 : 0;
  const valueRowCount = Math.max(1, rowCount - firstValueRow);
  const valueColCount = Math.max(1, colCount - firstValueCol);
  const valueCells = Array.from({ length: valueRowCount }, (_, seriesIndex) => (
    Array.from({ length: valueColCount }, (_, categoryIndex) => (
      cellRows[firstValueRow + seriesIndex]?.[firstValueCol + categoryIndex]
    )).filter((cell): cell is CellCoord => !!cell)
  ));

  return {
    categoryLabelCells: Array.from({ length: valueColCount }, (_, index) => (
      hasCategoryLabels ? cellRows[0]?.[firstValueCol + index] ?? null : null
    )),
    categoryLabelFallbacks: Array.from({ length: valueColCount }, (_, index) => `${index + 1}`),
    hasCategoryLabels,
    hasSeriesLabels,
    orientation: "rows",
    seriesLabelCells: Array.from({ length: valueRowCount }, (_, index) => (
      hasSeriesLabels ? cellRows[firstValueRow + index]?.[0] ?? null : null
    )),
    seriesLabelFallbacks: Array.from({ length: valueRowCount }, (_, index) => `Series ${index + 1}`),
    valueCells,
    valueRange: getCellEnvelope(valueCells.flat()),
  };
}

function createIncludedColumns(
  startCol: number,
  endCol: number,
  options: ResolveRangeChartDataOptions,
): number[] {
  return Array.from({ length: endCol - startCol + 1 }, (_, index) => startCol + index)
    .filter((col) => options.includeColumn?.(col) ?? true);
}

function createCellRows(
  startRow: number,
  endRow: number,
  columns: readonly number[],
  options: ResolveRangeChartDataOptions,
): CellCoord[][] {
  if (columns.length === 0) return [];
  return Array.from({ length: endRow - startRow + 1 }, (_, index) => startRow + index)
    .filter((row) => options.includeRow?.(row) ?? true)
    .map((row) => columns.map((col) => ({ row, col })));
}

function getCellEnvelope(cells: readonly CellCoord[]): { start: CellCoord; end: CellCoord } {
  const first = cells[0] ?? { row: 0, col: 0 };
  let minRow = first.row;
  let minCol = first.col;
  let maxRow = first.row;
  let maxCol = first.col;
  for (const cell of cells.slice(1)) {
    minRow = Math.min(minRow, cell.row);
    minCol = Math.min(minCol, cell.col);
    maxRow = Math.max(maxRow, cell.row);
    maxCol = Math.max(maxCol, cell.col);
  }
  return {
    start: { row: minRow, col: minCol },
    end: { row: maxRow, col: maxCol },
  };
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
