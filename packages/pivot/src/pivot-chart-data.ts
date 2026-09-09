import {
  isNumericValue,
  type NumericBackend,
} from "@msheet/core/numeric";
import type {
  ChartDataSource,
  ResolvedChartData,
  ResolvedChartSeries,
} from "@msheet/core/types";
import type { PivotTabularLayoutCell, PivotTabularLayout, PivotGeneratedRegion } from "./layout";
import type { ResolvedPivotSourceField } from "./source";
import type { PivotResult } from "./types";

export interface PivotChartDataInput {
  sourceFields: readonly ResolvedPivotSourceField[] | null;
  result: PivotResult | null;
  layout: PivotTabularLayout | null;
  region: PivotGeneratedRegion | null;
}
import {
  formatPivotMemberValue,
  type PivotMemberDisplayOptions,
} from "./member-display";
import type { PivotMemberReference, PivotSourceField } from "./types";

type PivotChartSource = Extract<
  ChartDataSource,
  { kind: "pivotTableResult" }
>;

interface PivotChartValue {
  categoryKey: string;
  categoryLabel: string;
  cell: { row: number; col: number };
  seriesKey: string;
  seriesLabel: string;
  value: number | null;
}

/**
 * Projects a PivotTable's semantic value cells into chart data. Unlike an
 * ordinary chart over the generated rectangle, a PivotChart excludes report
 * grand totals and subtotals while retaining the visible field order.
 */
export function resolvePivotChartData(
  source: PivotChartSource,
  state: PivotChartDataInput,
  numericBackend: NumericBackend,
  displayOptions: PivotMemberDisplayOptions = {},
): ResolvedChartData | null {
  if (!state.layout || !state.region || !state.result) return null;
  const measureById = new Map(
    state.result.measures.map((measure) => [measure.id, measure] as const),
  );
  const fieldById = new Map(
    (state.sourceFields ?? []).map((field) => [field.id, field] as const),
  );
  const hasRowFields = state.layout.cells.some((cell) => (
    cell.coordinates?.row.length
  ));
  const hasColumnFields = state.layout.cells.some((cell) => (
    cell.coordinates?.column.length
  ));
  const values = [...state.layout.cells]
    .sort((left, right) => (
      left.offset.row - right.offset.row
      || left.offset.col - right.offset.col
    ))
    .flatMap((cell): PivotChartValue[] => {
      if (!isPivotChartValueCell(cell)) return [];
      const { column, measureId, row } = cell.coordinates;
      if (
        (hasRowFields && row.length === 0)
        || (hasColumnFields && column.length === 0)
      ) {
        return [];
      }
      const categoryPath = hasRowFields ? row : column;
      const seriesPath = hasRowFields ? column : [];
      const measure = measureById.get(measureId);
      const categoryLabel = formatPivotChartPath(
        categoryPath,
        numericBackend,
        fieldById,
        displayOptions,
      )
        || "Total";
      const seriesPathLabel = formatPivotChartPath(
        seriesPath,
        numericBackend,
        fieldById,
        displayOptions,
      );
      const seriesLabel = seriesPathLabel
        ? state.result!.measures.length > 1
          ? `${seriesPathLabel} · ${measure?.caption ?? measureId}`
          : seriesPathLabel
        : measure?.caption ?? measureId;
      return [{
        categoryKey: createPivotChartPathKey(categoryPath),
        categoryLabel,
        cell: {
          row: state.region!.anchor.row + cell.offset.row,
          col: state.region!.anchor.col + cell.offset.col,
        },
        seriesKey: JSON.stringify([
          createPivotChartPathKey(seriesPath),
          measureId,
        ]),
        seriesLabel,
        value: isNumericValue(cell.value)
          ? numericBackend.toApproxNumber(cell.value)
          : null,
      }];
    });
  if (values.length === 0) return null;

  const categories = new Map<string, string>();
  const series = new Map<string, { label: string; index: number }>();
  for (const value of values) {
    if (!categories.has(value.categoryKey)) {
      categories.set(value.categoryKey, value.categoryLabel);
    }
    if (!series.has(value.seriesKey)) {
      series.set(value.seriesKey, {
        index: series.size,
        label: value.seriesLabel,
      });
    }
  }
  const categoryKeys = [...categories.keys()];
  const valueByCoordinate = new Map(
    values.map((value) => [
      JSON.stringify([value.categoryKey, value.seriesKey]),
      value,
    ] as const),
  );
  const resolvedSeries: ResolvedChartSeries[] = [...series.entries()].map(
    ([seriesKey, entry]) => {
      const cells = categoryKeys.map((categoryKey) => (
        valueByCoordinate.get(JSON.stringify([categoryKey, seriesKey]))
      ));
      return {
        name: entry.label,
        semanticKey: seriesKey,
        sourceIndex: entry.index,
        valueCells: cells.flatMap((value) => value ? [value.cell] : []),
        values: cells.map((value) => value?.value ?? null),
      };
    },
  );

  return {
    categories: [...categories.values()],
    source: { ...source },
    series: resolvedSeries,
  };
}

function isPivotChartValueCell(
  cell: PivotTabularLayoutCell,
): cell is PivotTabularLayoutCell & {
  coordinates: NonNullable<PivotTabularLayoutCell["coordinates"]>;
} {
  const coordinates = cell.coordinates;
  if (!coordinates) return false;
  const hasRows = coordinates.row.length > 0;
  const hasColumns = coordinates.column.length > 0;
  if (hasRows && hasColumns) return cell.role === "value";
  if (hasRows) {
    return cell.role === "value" || cell.role === "rowGrandTotal";
  }
  if (hasColumns) {
    return cell.role === "value" || cell.role === "columnGrandTotal";
  }
  return cell.role === "value" || cell.role === "grandTotal";
}

function createPivotChartPathKey(
  path: readonly PivotMemberReference[],
): string {
  return JSON.stringify(path.map((member) => member.memberId));
}

function formatPivotChartPath(
  path: readonly PivotMemberReference[],
  numericBackend: NumericBackend,
  fieldById: ReadonlyMap<string, PivotSourceField>,
  displayOptions: PivotMemberDisplayOptions,
): string {
  return path
    .map((member) => formatPivotMemberValue(
      member.displayValue,
      numericBackend,
      fieldById.get(member.fieldId),
      displayOptions,
    ))
    .filter(Boolean)
    .join(" / ");
}
