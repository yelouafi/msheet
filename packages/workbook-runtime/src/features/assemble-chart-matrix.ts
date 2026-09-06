import { chartLabelText } from "./chart-label-text";
import { colToLetter } from "@msheet/core/cell-address";
import { isNumericValue, numericToApproxNumber } from "@msheet/core/numeric";
import type { ChartSourceOrientation } from "@msheet/core/types";
import { ownData, type Immutable } from "../internal/owned-data";
import type { WorkbookCellSnapshot } from "../model/reference-read";
import type { CalculationBudget } from "../model/calculation-limits";
import { restoreValue } from "../model/value";
import type { ChartReferencePoint } from "./chart-reference-vectors";

export interface ChartMatrixCell {
  readonly sheetId: string;
  readonly row: number;
  readonly col: number;
  readonly cell: WorkbookCellSnapshot | null;
}
export interface ChartMatrixLabel {
  readonly text: string;
  readonly fallback: string;
  readonly source: Immutable<ChartMatrixCell> | null;
}
export interface ChartMatrixCategory extends ChartMatrixLabel {
  readonly index: number;
}
export interface ChartMatrixSeries {
  readonly sourceIndex: number;
  readonly name: string;
  readonly label: Immutable<ChartMatrixLabel>;
  readonly values: readonly Immutable<ChartReferencePoint>[];
}
export interface ChartMatrixReadModel {
  readonly orientation: ChartSourceOrientation;
  readonly hasCategoryLabels: boolean;
  readonly hasSeriesLabels: boolean;
  readonly categories: readonly Immutable<ChartMatrixCategory>[];
  readonly series: readonly Immutable<ChartMatrixSeries>[];
}

/** Assemble a logical matrix already selected by the source owner. Coordinates
 * retain their sheet identity and may be discontinuous or repeated. No envelope
 * is used to infer membership. Source resolution precedes this stage; visibility projects the resulting
 * layout without redefining roles. It never reads live workbook state. */
export function assembleChartMatrix(matrix: readonly (readonly (Immutable<ChartMatrixCell> | null)[])[],
  orientation: ChartSourceOrientation, hasHeaderRow: boolean | undefined, budget: CalculationBudget): Immutable<ChartMatrixReadModel> | null {
  if (orientation !== "rows" && orientation !== "columns") throw new TypeError("Invalid chart source orientation.");
  budget.charge("maxCellReads", matrix.length);
  const rowCount = matrix.length, colCount = matrix[0]?.length ?? 0;
  for (const row of matrix) if (row.length !== colCount) throw new TypeError("Chart source matrix must be rectangular.");
  if (!rowCount || !colCount) return null;
  budget.charge("maxMaterializedCells", rowCount * colCount);
  const columns = orientation === "columns";
  const hasSeriesLabels = columns ? (hasHeaderRow ?? rowCount > 1) : colCount > 1;
  const hasCategoryLabels = columns ? (hasHeaderRow === false ? colCount > 1 : colCount > 1 && rowCount > 1)
    : hasHeaderRow !== false && rowCount > 1 && colCount > 1;
  const firstRow = (columns ? hasSeriesLabels : hasCategoryLabels) ? 1 : 0;
  const firstCol = (columns ? hasCategoryLabels : hasSeriesLabels) ? 1 : 0;
  const categoryCount = columns ? rowCount - firstRow : colCount - firstCol;
  const seriesCount = columns ? colCount - firstCol : rowCount - firstRow;
  if (!categoryCount || !seriesCount) return null;
  const label = (source: Immutable<ChartMatrixCell> | null, fallback: string): ChartMatrixLabel => {
    budget.charge("maxCellReads", 1);
    const raw = chartLabelText(source?.cell);
    const text = raw || fallback;
    budget.charge("maxExpressionSteps", text.length + fallback.length);
    budget.charge("maxMaterializedCells", 1);
    return {source, fallback, text};
  };
  const categories: ChartMatrixCategory[] = [];
  for (let index = 0; index < categoryCount; index++) categories.push({index, ...label(hasCategoryLabels
    ? columns ? matrix[firstRow + index][0] : matrix[0][firstCol + index] : null, String(index + 1))});
  const series: ChartMatrixSeries[] = [], usedNames = new Set<string>();
  for (let sourceIndex = 0; sourceIndex < seriesCount; sourceIndex++) {
    const fallback = columns && !hasSeriesLabels ? `Series ${matrix[firstRow][firstCol + sourceIndex] ? colToLetter(matrix[firstRow][firstCol + sourceIndex]!.col) : sourceIndex + 1}`
      : `Series ${sourceIndex + 1}`;
    const seriesLabel = label(hasSeriesLabels ? columns ? matrix[0][firstCol + sourceIndex] : matrix[firstRow + sourceIndex][0] : null, fallback);
    const base = seriesLabel.text;
    let name = base, suffix = 2;
    while (usedNames.has(name)) {
      budget.charge("maxExpressionSteps", 1);
      name = `${base} ${suffix++}`;
      budget.charge("maxExpressionSteps", name.length);
    }
    usedNames.add(name);
    const values: ChartReferencePoint[] = [];
    for (let index = 0; index < categoryCount; index++) {
      budget.charge("maxCellReads", 1);
      budget.charge("maxMaterializedCells", 1);
      const source = columns ? matrix[firstRow + index][firstCol + sourceIndex] : matrix[firstRow + sourceIndex][firstCol + index];
      const value = source?.cell ? restoreValue(source.cell.value) : null;
      values.push(source ? {...source, index, numericValue: isNumericValue(value) ? numericToApproxNumber(value) : null}
        : {index, sheetId: null, row: null, col: null, cell: null, numericValue: null});
    }
    series.push({sourceIndex, name, label: {...seriesLabel, text: name}, values});
  }
  return ownData({orientation, hasCategoryLabels, hasSeriesLabels, categories, series});
}
