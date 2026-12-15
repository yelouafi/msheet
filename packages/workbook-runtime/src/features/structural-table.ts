import {filterBody, prepareFilterSnapshotRows} from "./filter-snapshot-rows";
import { normalizeBounds } from "@msheet/core/bounds";
import { createSpreadsheetTableColumnNames } from "@msheet/core/tables";
import type { AuthoredTable } from "../model/workbook";
import type { AxisProjection } from "../internal/axis-splice";
import { projectStructuralRange } from "../internal/structural-range";
import { ownData, type Immutable } from "../internal/owned-data";
import { equalData } from "../internal/equal-data";
import type { CalculationBudget } from "../model/calculation-limits";
import { prepareStructuralFilters } from "./structural-filters";

/** Table ownership projection. The root reserves added column identities and
 * settles formulas, generated cells and removed-column dependents separately. */
export function prepareStructuralTable(table: Immutable<AuthoredTable>, axis: "row" | "col", splice: AxisProjection,
  additions: readonly {readonly id: string; readonly name?: string}[], budget: CalculationBudget, includeInsertionBoundary = false, droppedBodies?: {top: number; bottom: number}[]) {
  const bounds = normalizeBounds(table.range);
  const leadingBoundary = axis === "row" ? bounds.topLeft.row + (table.hasHeaders ? 1 : 0) : bounds.topLeft.col;
  const trailingBoundary = axis === "row" ? bounds.bottomRight.row + 1 - (table.showTotals ? 1 : 0) : bounds.bottomRight.col + 1;
  const targetedInsertion = includeInsertionBoundary && splice.kind === "insert"
    && splice.index >= leadingBoundary && splice.index <= trailingBoundary;
  if (includeInsertionBoundary && !targetedInsertion) throw new TypeError("Targeted table insertion must be within its editable boundaries.");
  if (targetedInsertion && splice.count > splice.nextSize - 1 - bounds.bottomRight[axis])
    throw new TypeError("Table insertion exceeds the worksheet axis.");
  const range = targetedInsertion ? {...table.range, start: bounds.topLeft, end: {...bounds.bottomRight, [axis]: bounds.bottomRight[axis] + splice.count}}
    : projectStructuralRange(table.range, axis, splice);
  const width = bounds.bottomRight.col - bounds.topLeft.col + 1;
  if (table.columns.length !== width) throw new TypeError("Table columns must match structural geometry.");
  const addedCount = axis === "col" && splice.kind === "insert"
    && (targetedInsertion || splice.index > bounds.topLeft.col && splice.index <= bounds.bottomRight.col
      && splice.index < splice.size - splice.count) ? splice.count : 0;
  if (additions.length !== addedCount) throw new TypeError("Structural columns require exact reserved additions.");
  const ids = new Set<string>();
  for (const [index, column] of table.columns.entries()) {
    budget.charge("maxCellReads", 1);
    if (column.index !== index || !column.id || ids.has(column.id)) throw new TypeError("Invalid table column ownership.");
    ids.add(column.id);
  }
  for (const column of additions) {
    budget.charge("maxCellReads", 1);
    if (typeof column.id !== "string" || !column.id || ids.has(column.id)
      || column.name !== undefined && typeof column.name !== "string") throw new TypeError("New columns require distinct reserved identities.");
    ids.add(column.id);
  }
  if (!range) return ownData({table: null, addedColumns: [], removedColumns: table.columns});
  const nextBounds = normalizeBounds(range);
  const removedColumns: Immutable<AuthoredTable["columns"][number]>[] = [];
  const retained: Immutable<AuthoredTable["columns"][number]>[] = [];
  for (const column of table.columns) {
    budget.charge("maxMaterializedCells", 1);
    const destination = axis === "col" ? splice.mapIndex(bounds.topLeft.col + column.index) : bounds.topLeft.col + column.index;
    if (destination === null) {removedColumns.push(column); continue;}
    let next = {...column, index: destination - nextBounds.topLeft.col};
    if (axis === "row" && column.calculatedFormulaOverrides) {
      const overrides: Record<number, true> = Object.create(null);
      for (const key of Object.keys(column.calculatedFormulaOverrides)) {
        budget.charge("maxCellReads", 1);
        const row = Number(key);
        if (String(row) !== key) throw new TypeError("Invalid table formula override row.");
        const mapped = splice.mapIndex(row);
        if (mapped !== null) {budget.charge("maxMaterializedCells", 1); overrides[mapped] = true;}
      }
      next = {...next, calculatedFormulaOverrides: overrides};
    }
    retained.push(equalData(next, column) ? column : ownData(next));
  }
  // Reserve all surviving names first: an inserted column cannot rename a later
  // existing owner just because it appears earlier in physical column order.
  budget.charge("maxMaterializedCells", retained.length + additions.length);
  const names = createSpreadsheetTableColumnNames(retained.length + additions.length,
    [...retained.map(column => column.name), ...additions.map((column, index) => column.name?.trim() ? column.name : `Column${splice.index - nextBounds.topLeft.col + index + 1}`)]);
  if (retained.some((column, index) => names[index] !== column.name)) throw new TypeError("Invalid existing table column names.");
  const addedColumns = additions.map((column, index) => ownData({id: column.id, name: names[retained.length + index],
    index: splice.index - nextBounds.topLeft.col + index}));
  const columns: Immutable<AuthoredTable["columns"][number]>[] = [...retained, ...addedColumns].sort((a, b) => {
    budget.charge("maxDependencyEdges", 1); return a.index - b.index;
  });
  const hasHeaders = table.hasHeaders && (axis !== "row" || splice.mapIndex(bounds.topLeft.row) !== null);
  const showTotals = table.showTotals && (axis !== "row" || splice.mapIndex(bounds.bottomRight.row) !== null);
  if (table.filter && !hasHeaders) droppedBodies?.push(filterBody(table));
  const projectedFilter = table.filter && hasHeaders ? prepareStructuralFilters({table: {...table.filter, range: table.range,
    hasHeaders: table.hasHeaders, hasTotals: !!table.showTotals}}, axis, splice, budget, droppedBodies)!.table : undefined;
  const {showTotals: _previousTotals, filter: _previousFilter, ...metadata} = table;
  let next: Immutable<AuthoredTable> = {...metadata, range, columns, hasHeaders, ...(showTotals === undefined ? {} : {showTotals})};
  if (projectedFilter) {
    const {criteria, sort} = projectedFilter;
    const hiddenRows = prepareFilterSnapshotRows(projectedFilter.hiddenRows,
      {top: range.start.row + Number(hasHeaders), bottom: range.end.row - Number(!!showTotals)}, budget);
    next = {...next, filter: {criteria, ...(sort ? {sort} : {}), hiddenRows}};
  }
  return ownData({table: equalData(next, table) ? table : next, addedColumns, removedColumns});
}
