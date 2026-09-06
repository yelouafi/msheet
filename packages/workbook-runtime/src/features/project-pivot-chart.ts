import type { CellCoord } from "@msheet/core/types";
import type { PivotTabularLayout, PivotMemberReference } from "@msheet/pivot";
import type { StoredDomain, StoredValue } from "../model/value";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";

export interface PivotChartProjection {
  readonly categories: readonly {readonly index: number; readonly key: string; readonly text: string}[];
  readonly series: readonly {
    readonly sourceIndex: number;
    readonly semanticKey: string;
    readonly name: string;
    readonly points: readonly {readonly index: number; readonly offset: Immutable<CellCoord> | null; readonly value: Immutable<StoredValue>}[];
  }[];
}

/** Semantic chart membership comes from retained layout coordinates and roles,
 * not the report rectangle. Missing category/series intersections retain an
 * explicit null slot; they cannot shift subsequent cell provenance. */
export function projectPivotChart(layout: Immutable<StoredDomain<PivotTabularLayout>>,
  measures: readonly {readonly id: string; readonly caption: string}[],
  formatMember: (member: Immutable<StoredDomain<PivotMemberReference>>) => string,
  budget: CalculationBudget): Immutable<PivotChartProjection> | null {
  budget.charge("maxMaterializedCells", measures.length + layout.cells.length);
  const byMeasure = new Map(measures.map(measure => [measure.id, measure.caption]));
  let hasRows = false, hasColumns = false;
  for (const cell of layout.cells) {
    budget.charge("maxCellReads", 1);
    hasRows ||= !!cell.coordinates?.row.length;
    hasColumns ||= !!cell.coordinates?.column.length;
  }
  const cells = [...layout.cells].sort((a, b) => {budget.charge("maxExpressionSteps", 1); return a.offset.row - b.offset.row || a.offset.col - b.offset.col;});
  const key = (path: readonly Immutable<StoredDomain<PivotMemberReference>>[]) => {
    budget.charge("maxMaterializedCells", path.length);
    const ids = path.map(member => {budget.charge("maxExpressionSteps", member.memberId.length); return member.memberId;});
    return JSON.stringify(ids);
  };
  const label = (path: readonly Immutable<StoredDomain<PivotMemberReference>>[]) => {
    budget.charge("maxMaterializedCells", path.length);
    return path.map(member => {
      budget.charge("maxCellReads", 1);
      const text = formatMember(member);
      budget.charge("maxExpressionSteps", text.length);
      return text;
    }).filter(Boolean).join(" / ");
  };
  const categories = new Map<string, {index: number; key: string; text: string}>();
  const series = new Map<string, {sourceIndex: number; semanticKey: string; name: string;
    values: Map<number, {offset: Immutable<CellCoord>; value: Immutable<StoredValue>}>}>();
  for (const cell of cells) {
    budget.charge("maxCellReads", 1);
    const coordinates = cell.coordinates;
    if (!coordinates || hasRows && !coordinates.row.length || hasColumns && !coordinates.column.length) continue;
    const rows = coordinates.row.length > 0, columns = coordinates.column.length > 0;
    if (cell.role !== "value" && !(rows && !columns && cell.role === "rowGrandTotal")
      && !(!rows && columns && cell.role === "columnGrandTotal") && !(!rows && !columns && cell.role === "grandTotal")) continue;
    if (!byMeasure.has(coordinates.measureId)) throw new TypeError("Pivot chart cell refers to a missing measure.");
    const categoryPath = hasRows ? coordinates.row : coordinates.column, seriesPath = hasRows ? coordinates.column : [];
    const categoryKey = key(categoryPath), seriesKey = JSON.stringify([key(seriesPath), coordinates.measureId]);
    budget.charge("maxExpressionSteps", categoryKey.length + seriesKey.length);
    let category = categories.get(categoryKey);
    if (!category) {
      budget.charge("maxMaterializedCells", 1);
      category = {index: categories.size, key: categoryKey, text: label(categoryPath) || "Total"};
      categories.set(categoryKey, category);
    }
    let item = series.get(seriesKey);
    if (!item) {
      budget.charge("maxMaterializedCells", 1);
      const pathLabel = label(seriesPath), caption = byMeasure.get(coordinates.measureId)!;
      const name = pathLabel ? measures.length > 1 ? `${pathLabel} · ${caption}` : pathLabel : caption;
      budget.charge("maxExpressionSteps", name.length);
      item = {sourceIndex: series.size, semanticKey: seriesKey, name, values: new Map()};
      series.set(seriesKey, item);
    }
    if (item.values.has(category.index)) throw new TypeError("Duplicate Pivot chart semantic coordinate.");
    budget.charge("maxMaterializedCells", 1);
    item.values.set(category.index, {offset: cell.offset, value: cell.value});
  }
  if (!series.size) return null;
  budget.charge("maxMaterializedCells", categories.size * series.size + categories.size + series.size);
  return ownData({categories: [...categories.values()], series: [...series.values()].map(item => ({
    sourceIndex: item.sourceIndex, semanticKey: item.semanticKey, name: item.name,
    points: [...categories.values()].map(category => {
      budget.charge("maxCellReads", 1);
      const value = item.values.get(category.index);
      return {index: category.index, offset: value?.offset ?? null, value: value?.value ?? null};
    }),
  }))});
}
