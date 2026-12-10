import {readSheetFilteredRows} from "./read-sheet-filtered-rows";
import {captureAxisOutlines, type CapturedAxisOutlines} from "./features/whole-axis-outlines";
import {captureAxisMetadata} from "./features/whole-axis-metadata";
import {axisSpans, resolveWholeAxisRanges} from "./features/whole-axis-ranges";
import {MAX_ROWS, MAX_COLS} from "@msheet/core/cell-address";
import {captureAxisFormats, type CapturedAxisFormats} from "./features/captured-axis-formats";
import type {ColorSpec, ColorTheme} from "@msheet/core/colors";
import {PackedCellCodec} from "./internal/packed-cell-codec";
import type {RangeTransferSheetStores} from "./range-transfer-contract";
import {captureRangeValues} from "./features/capture-range-values";
import type {CellStore} from "./internal/cell-store";
import type {StoredValue} from "./model/value";
import {captureRangeRules} from "./features/capture-range-rules";
import {copyRangeBorders} from "./features/copy-range-borders";
import {normalizeBounds} from "@msheet/core/bounds";
import type {CellRange, CellCoord} from "@msheet/core/types";
import {CellEditor, readStoredCell, storedCellsInRange} from "./internal/cell-store";
import {ownData, type Immutable} from "./internal/owned-data";
import type {AuthoredCell, AuthoredSheet, CalculatedCell, WorkbookState} from "./model/workbook";
import type {CalculationBudget} from "./model/calculation-limits";
import {getCopyRangeGeometry} from "./features/copy-range-geometry";
import {prepareCopyRangeSource} from "./features/copy-range-source";
import {validateCopyRangeOwners} from "./features/copy-range-guards";
import {activeFilterRegions} from "./features/filter-visibility";
import {readVisibleRanges} from "./read-visible-ranges";
import {packVisibleCopySource} from "./features/visible-copy-source";

export interface VisibleCopySource {
  readonly rows: readonly {readonly start: number; readonly end: number}[];
  readonly cols: readonly {readonly start: number; readonly end: number}[];
}
export interface RangeCaptureOptions {readonly visibleCellsInFilterMode?: boolean}

declare const rangeCopySourceBrand: unique symbol;
/** In-process captured copy capability, like an opaque history token. It is not
 * a document or a browser clipboard serialization format. */
export interface WorkbookRangeCopySource {
  readonly [rangeCopySourceBrand]: true;
  readonly axis?: "columns" | "rows" | "sheet";
  readonly sheetId: string;
  readonly range: Immutable<CellRange>;
  readonly rows: number;
  readonly cols: number;
  readonly visibleSource?: VisibleCopySource;
}
export interface CapturedRangeCopySource {
  readonly visibleSource?: VisibleCopySource;
  readonly axis?: WorkbookRangeCopySource["axis"];
  readonly axisFormats?: CapturedAxisFormats;
  readonly axisOutlines?: CapturedAxisOutlines;
  readonly colorContext?: {readonly defaultTextColor: ColorSpec; readonly colorTheme?: ColorTheme; readonly formulaHyperlinkCells?: readonly Immutable<CellCoord>[]};
  readonly sheet: Immutable<Pick<AuthoredSheet, "id" | "name" | "gridRows" | "gridCols" | "merges"> & RangeTransferSheetStores>;
  readonly values?: CellStore<StoredValue>;
  readonly range: Immutable<CellRange>;
}
const captures = new WeakMap<object, CapturedRangeCopySource>();
const origins = new WeakMap<WorkbookRangeCopySource, object>();
export const readRangeCopySourceOrigin = (source: WorkbookRangeCopySource) => origins.get(source);

/** Retain authored metadata and materialized source values from one snapshot.
 * Only sparse cells inside the selection are retained by the capability. */
export function captureRangeCopySource(state: Immutable<WorkbookState>, sheetId: string, range: Immutable<CellRange>, budget: CalculationBudget, origin?: object, options: RangeCaptureOptions = {}): WorkbookRangeCopySource {
  if (typeof sheetId !== "string" || !Object.hasOwn(state.document.sheets, sheetId)) throw new TypeError("Missing copy source worksheet.");
  if (!range?.start || !range.end || range.sheet !== undefined || ![range.start.row, range.start.col, range.end.row, range.end.col].every(value => Number.isSafeInteger(value) && value >= 0))
    throw new TypeError("Invalid copy source range.");
  const original = state.document.sheets[sheetId], grid = {rows: original.gridRows, cols: original.gridCols};
  const resolved = resolveWholeAxisRanges([range], grid, budget);
  let axis: WorkbookRangeCopySource["axis"] = resolved.wholeSheet ? "sheet" : resolved.wholeColumns.length === 1 ? "columns" : resolved.wholeRows.length === 1 ? "rows" : undefined;
  if (resolved.cellRanges.length !== 1 || axis && resolved.partialRanges.length) throw new TypeError("Copy requires one contiguous source range.");
  let bounds = normalizeBounds(resolved.cellRanges[0]);
  getCopyRangeGeometry(grid, grid, bounds, bounds.topLeft);
  // Source Pivot values are copyable. Reuse the geometry/merge guard with a blank
  // synthetic destination so no generated source owner is treated as a write.
  validateCopyRangeOwners({...grid, merges: original.merges}, {...grid, merges: {}, calculated: null}, bounds, bounds.topLeft, budget);
  if (options.visibleCellsInFilterMode && activeFilterRegions(original, Object.values(state.document.tables), budget).length) {
    const visible = readVisibleRanges({...original, filteredRows: readSheetFilteredRows(state.document, sheetId)},
      [{start: bounds.topLeft, end: bounds.bottomRight}], budget);
    if (!visible.length) throw new TypeError("No visible cells to copy.");
    if (visible.length > 1) return registerRangeCopySource(packVisibleCopySource({sheet: original,
      calculated: state.calculation.cells[sheetId] ?? null, generated: state.calculation.generated[sheetId],
      defaultTextColor: state.document.defaultTextColor, colorTheme: state.document.colorTheme}, bounds, visible, budget), origin);
    // Keep finite intent even when this block reaches the worksheet sentinel.
    // Decoding the block as a new selection would reintroduce whole-axis intent.
    bounds = normalizeBounds(visible[0]);
    axis = undefined;
  }
  const materialized = prepareCopyRangeSource({...grid, rowFormats: original.rowFormats, columnFormats: original.columnFormats, cells: original.cells, calculated: state.calculation.cells[sheetId] ?? null,
    generated: state.calculation.generated[sheetId]}, bounds, budget);
  const formulaHyperlinkCells: CellCoord[] = [];
  const cells = new CellEditor<AuthoredCell>(null, new PackedCellCodec<AuthoredCell>());
  for (const [row, col, cell] of storedCellsInRange(materialized, bounds.topLeft.row, bounds.topLeft.col, bounds.bottomRight.row, bounds.bottomRight.col,
    () => budget.charge("maxCellReads", 1))) {
    budget.charge("maxMaterializedCells", 1); cells.set(row, col, cell);
    if (cell.content.kind === "formula") {
      budget.charge("maxCellReads", 1);
      const calculated = readStoredCell<CalculatedCell>(state.calculation.cells[sheetId] ?? null, row, col);
      if (calculated.present && calculated.value.hyperlinkTarget !== undefined) {
        budget.charge("maxMaterializedCells", 1); formulaHyperlinkCells.push({row, col});
      }
    }
  }
  const capturedRange = ownData({start: {row: bounds.topLeft.row, col: bounds.topLeft.col}, end: {row: bounds.bottomRight.row, col: bounds.bottomRight.col}});
  const values = captureRangeValues({cells: original.cells, calculated: state.calculation.cells[sheetId] ?? null,
    generated: state.calculation.generated[sheetId]}, bounds, budget);
  const metadata = captureAxisMetadata(original, axis, bounds, state.automaticRows ?? [], sheetId, budget);
  const axisOutlines = captureAxisOutlines(original, axis, bounds, budget);
  const spans = axisSpans(axis);
  const rules = captureRangeRules(original, {topLeft: bounds.topLeft, bottomRight: {
    row: spans.rows ? MAX_ROWS - 1 : bounds.bottomRight.row,
    col: spans.cols ? MAX_COLS - 1 : bounds.bottomRight.col}}, budget);
  const borderEdges = copyRangeBorders({...grid, edges: original.borderEdges}, {...grid, edges: {}}, bounds, bounds.topLeft, budget);
  const axisFormats = captureAxisFormats(original, {start: capturedRange.start, end: {
    row: spans.rows ? MAX_ROWS - 1 : capturedRange.end.row,
    col: spans.cols ? MAX_COLS - 1 : capturedRange.end.col}}, budget);
  return registerRangeCopySource(ownData({...(axis ? {axis} : {}), ...(axisFormats ? {axisFormats} : {}), ...(axisOutlines ? {axisOutlines} : {}), colorContext: {defaultTextColor: state.document.defaultTextColor ?? "#000000",
    ...(formulaHyperlinkCells.length ? {formulaHyperlinkCells} : {}),
    ...(state.document.colorTheme ? {colorTheme: state.document.colorTheme} : {})}, sheet: {id: original.id, name: original.name, gridRows: original.gridRows, gridCols: original.gridCols,
    cells: cells.finish().cells, merges: {}, borderEdges, ...metadata, ...rules}, range: capturedRange, values}), origin);
}

export function readRangeCopySource(token: WorkbookRangeCopySource): CapturedRangeCopySource {
  if (!token || typeof token !== "object" || !captures.has(token)) throw new TypeError("Unknown captured range copy source.");
  return captures.get(token)!;
}

/** Internal registration accepts only completed, validated range ownership. */
export function registerRangeCopySource(captured: CapturedRangeCopySource, origin?: object): WorkbookRangeCopySource {
  const range = captured.range;
  const token = ownData({...(captured.axis ? {axis: captured.axis} : {}), sheetId: captured.sheet.id, range,
    ...(captured.visibleSource ? {visibleSource: captured.visibleSource} : {}),
    rows: range.end.row - range.start.row + 1, cols: range.end.col - range.start.col + 1}) as unknown as WorkbookRangeCopySource;
  captures.set(token, ownData(captured));
  if (origin) origins.set(token, origin);
  return token;
}

/** Multi-area copies retain gaps unless the areas are exactly the bounding box's
 * visible blocks (the selection produced by Select Visible Cells). */
export function captureCopyRanges(state: Immutable<WorkbookState>, sheetId: string, ranges: readonly Immutable<CellRange>[], createBudget: () => CalculationBudget, origin?: object) {
  const budget = createBudget();
  if (ranges.length === 1) return [captureRangeCopySource(state, sheetId, ranges[0], budget, origin, {visibleCellsInFilterMode: true})];
  const sheet = state.document.sheets[sheetId];
  if (!sheet || !ranges.length) throw new TypeError("Missing copy source worksheet.");
  if (activeFilterRegions(sheet, Object.values(state.document.tables), budget).length) {
    const bounds = ranges.map(normalizeBounds);
    budget.charge("maxMaterializedCells", bounds.length);
    const range = {start: {row: Math.min(...bounds.map(b => b.topLeft.row)), col: Math.min(...bounds.map(b => b.topLeft.col))},
      end: {row: Math.max(...bounds.map(b => b.bottomRight.row)), col: Math.max(...bounds.map(b => b.bottomRight.col))}};
    const blocks = readVisibleRanges({...sheet, filteredRows: readSheetFilteredRows(state.document, sheetId)}, [range], budget);
    const keys = new Set(blocks.map(b => `${b.start.row}:${b.start.col}:${b.end.row}:${b.end.col}`));
    budget.charge("maxMaterializedCells", keys.size);
    if (blocks.length === ranges.length && bounds.every(b => {
      budget.charge("maxExpressionSteps", 1);
      return keys.delete(`${b.topLeft.row}:${b.topLeft.col}:${b.bottomRight.row}:${b.bottomRight.col}`);
    })) return [captureRangeCopySource(state, sheetId, range, budget, origin, {visibleCellsInFilterMode: true})];
  }
  // Ordinary areas are independent captures, each with the full calculation limits.
  return ranges.map(range => captureRangeCopySource(state, sheetId, range, createBudget(), origin));
}
