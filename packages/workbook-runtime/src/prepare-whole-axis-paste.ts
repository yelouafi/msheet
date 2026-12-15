import {doBoundsIntersect, normalizeBounds, type RectBounds} from "@msheet/core/bounds";
import type {CellCoord} from "@msheet/core/types";
import {mapAutomaticRows} from "./automatic-row-heights";
import {equalData} from "./internal/equal-data";
import type {Immutable} from "./internal/owned-data";
import type {CalculationBudget} from "./model/calculation-limits";
import type {AuthoredSheet, WorkbookState} from "./model/workbook";
import type {CapturedAxisOutlines} from "./features/whole-axis-outlines";
import {applyWholeAxisOutlineUpdate, createOutlineTransferAllocator, prepareWholeAxisOutlines} from "./features/whole-axis-outlines";
import {prepareWholeAxisMetadata} from "./features/whole-axis-metadata";
import {prepareWholeAxisTransfer} from "./features/whole-axis-transfer";
import {axisSpans} from "./features/whole-axis-ranges";

/** Shared ordinary/Formats axis participant. Cell and rule participants consume
 * its POST axes; no state is published until all participants have settled. */
export function prepareWholeAxisPaste(state: Immutable<WorkbookState>, source: Immutable<Pick<AuthoredSheet, "gridRows" | "gridCols" | "rowFormats" | "columnFormats"> & Partial<Pick<AuthoredSheet, "columnWidths" | "rowHeights" | "hiddenRows" | "hiddenColumns">>>, target: Immutable<AuthoredSheet>,
  axis: "rows" | "columns" | "sheet", capturedOutlines: CapturedAxisOutlines | undefined,
  originalBounds: Immutable<RectBounds>, start: Readonly<CellCoord>, budget: CalculationBudget) {
  const axes = prepareWholeAxisTransfer(source, target, axis, originalBounds, start, budget);
  const {rows, cols, bounds, end, grid} = wholeAxisPasteGeometry(source, target, axis, originalBounds, start);
  const refusal = checkWholeAxisPivot(state, target.id, {topLeft: start, bottomRight: end}, budget);
  const metadata = prepareWholeAxisMetadata(source, target, axis, bounds, start, grid, budget);
  const allocator = createOutlineTransferAllocator(state.document.sheets, state.identities.nextObject, budget);
  const outlines = prepareWholeAxisOutlines(target, capturedOutlines, axis, bounds, start, grid, allocator, budget).targetGroups;
  const visibilityChanged = !equalData(target.hiddenRows, {...target, ...metadata}.hiddenRows)
    || !equalData(target.hiddenColumns, {...target, ...metadata}.hiddenColumns)
    || !equalData(target.rowGroups, {...target, ...outlines}.rowGroups)
    || !equalData(target.columnGroups, {...target, ...outlines}.columnGroups);
  const rowState = axis !== "columns" ? mapAutomaticRows(state, budget, row =>
    row.sheetId === target.id && row.row >= start.row && row.row <= (axis === "sheet" ? grid.rows - 1 : end.row) ? null : row) : state;
  const changed = rowState !== state || Object.entries({...metadata, ...outlines}).some(([key, value]) => !equalData(target[key as keyof typeof metadata | keyof typeof outlines], value))
    || !equalData(target.rowFormats, axes.rowFormats) || !equalData(target.columnFormats, axes.columnFormats);
  const {rowFormats: _rows, columnFormats: _cols, ...withoutAxes} = target;
  const sheet = {...applyWholeAxisOutlineUpdate({...withoutAxes, ...(axes.rowFormats ? {rowFormats: axes.rowFormats} : {}),
    ...(axes.columnFormats ? {columnFormats: axes.columnFormats} : {})}, outlines), ...metadata};
  return {axes, metadata, outlines, nextObject: allocator.nextObject, rowState, visibilityChanged, changed, refusal,
    sheet, bounds, end, grid, rows, cols};
}

export function wholeAxisPasteGeometry(source: {gridRows: number; gridCols: number}, target: {gridRows: number; gridCols: number},
  axis: "rows" | "columns" | "sheet", originalBounds: Immutable<RectBounds>, start: Readonly<CellCoord>) {
  const spans = axisSpans(axis);
  const rows = spans.rows ? Math.max(source.gridRows, target.gridRows) : source.gridRows;
  const cols = spans.cols ? Math.max(source.gridCols, target.gridCols) : source.gridCols;
  const bounds = {...originalBounds, bottomRight: {row: spans.rows ? rows - 1 : originalBounds.bottomRight.row,
    col: spans.cols ? cols - 1 : originalBounds.bottomRight.col}};
  const end = {row: start.row + bounds.bottomRight.row - bounds.topLeft.row, col: start.col + bounds.bottomRight.col - bounds.topLeft.col};
  const grid = {rows: Math.max(target.gridRows, end.row + 1), cols: Math.max(target.gridCols, end.col + 1)};
  return {rows, cols, bounds, end, grid};
}
export function checkWholeAxisPivot(state: Immutable<WorkbookState>, sheetId: string, footprint: Immutable<RectBounds>, budget: CalculationBudget) {
  for (const region of state.calculation.generated[sheetId]?.regions ?? []) {
    budget.charge("maxExpressionSteps", 1);
    if (doBoundsIntersect(footprint, normalizeBounds(region.range)))
      return {status: "rejected" as const, code: "pivotResultCell", message: "Axis paste intersects a generated Pivot result."};
  }
  return undefined;
}
