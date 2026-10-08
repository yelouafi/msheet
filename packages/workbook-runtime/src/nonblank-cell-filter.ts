import type {GeneratedCell} from "./model/generated-sheet";
import type {CellFormat, CellRange} from "@msheet/core/types";
import {isCoordInBounds, normalizeBounds} from "@msheet/core/bounds";
import {storedCellsInRange, type CellStore} from "./internal/cell-store";
import type {NumericTree} from "./internal/numeric-tree";
import type {Immutable} from "./internal/owned-data";
import type {readCandidateCell} from "./features/candidate-cell";
import type {CalculationBudget} from "./model/calculation-limits";
import type {CellData} from "./model/cell";

/** A union of authored formatting, multiline text and explicit local ranges.
 * Effective conditional formatting remains a separate semantic read. */
export interface WorkbookNonBlankCellFilter {
  readonly formatFields?: readonly (keyof CellFormat)[];
  readonly multilineText?: boolean;
  readonly multilineDisplayFormat?: boolean;
  readonly includeRanges?: readonly CellRange[];
}
interface MatchCache {rows: WeakMap<object, boolean>; columns: WeakMap<object, boolean>; values: WeakMap<object, boolean>}
// Values are booleans only: cached queries never retain workbook trees. Bound the
// query-policy cache too; immutable unchanged subtrees can skip repeated scans.
const caches = new Map<string, readonly MatchCache[]>();
function queryCaches(key: string) {
  let result = caches.get(key);
  if (!result) {
    if (caches.size >= 16) caches.delete(caches.keys().next().value!);
    result = Array.from({length: 3}, () => ({rows: new WeakMap<object, boolean>(), columns: new WeakMap<object, boolean>(), values: new WeakMap<object, boolean>()}));
    caches.set(key, result);
  }
  return result;
}

export function createNonBlankCellFilter(source: Parameters<typeof readCandidateCell>[0], filter: WorkbookNonBlankCellFilter, budget: CalculationBudget, dimensions: {readonly rows: number; readonly columns: number}) {
  const fields = filter.formatFields ?? [], ranges = (filter.includeRanges ?? []).map(normalizeBounds);
  if (!Array.isArray(fields) || fields.some(field => typeof field !== "string")) throw new TypeError("Expected formatting field names.");
  budget.charge("maxExpressionSteps", fields.length + ranges.length);
  const retained = queryCaches(JSON.stringify([[...new Set(fields)].sort(), !!filter.multilineText, !!filter.multilineDisplayFormat]));
  const formatMatches = (format: Readonly<CellFormat> | undefined) => {
    if (!format) return false;
    budget.charge("maxExpressionSteps", fields.length);
    return fields.some((field: keyof CellFormat) => Object.hasOwn(format, field) && format[field] !== undefined)
      || !!filter.multilineDisplayFormat && hasLineBreak(format.displayFormat);
  };
  const iterators = [
    iterator(source.cells, value => formatMatches(value.format)
      || !!filter.multilineText && value.content?.kind === "literal" && hasLineBreak(value.content.value), retained[0]),
    iterator(source.calculated, value => !!filter.multilineText && hasLineBreak(value.value), retained[1]),
    iterator<GeneratedCell>(source.generated?.cells ?? null, value => !!filter.multilineText && hasLineBreak(value.value)
      || formatMatches(value.displayFormat === undefined ? undefined : {displayFormat: value.displayFormat}), retained[2]),
  ];
  return {
    cells: (layer: number, top: number, left: number, bottom: number, right: number) => iterators[layer](top, left, bottom, right),
    matches: (row: number, col: number, cell: CellData) => formatMatches(cell.format)
      || !!filter.multilineText && hasLineBreak(cell.value)
      || ranges.some(bounds => isCoordInBounds(bounds, {row, col})),
  };

  function iterator<Value>(tree: CellStore<Value>, matches: (value: Immutable<Value>) => boolean, cache: MatchCache) {
    function matchesValue(value: Immutable<Value>): boolean {
      if (value === null || typeof value !== "object") return matches(value);
      const retained = cache.values.get(value);
      if (retained !== undefined) return retained;
      const result = matches(value);
      cache.values.set(value, result); return result;
    }
    function containsColumns(node: NumericTree<Value>): boolean {
      if (!node) return false;
      budget.charge("maxExpressionSteps", 1);
      const retained = cache.columns.get(node); if (retained !== undefined) return retained;
      const result = node.kind === "leaf" ? matchesValue(node.value) : node.children.some(containsColumns);
      cache.columns.set(node, result); return result;
    }
    function containsRows(node: CellStore<Value>): boolean {
      if (!node) return false;
      budget.charge("maxExpressionSteps", 1);
      const retained = cache.rows.get(node); if (retained !== undefined) return retained;
      const result = node.kind === "leaf" ? containsColumns(node.value as NumericTree<Value>) : node.children.some(containsRows);
      cache.rows.set(node, result); return result;
    }
    return function* (top: number, left: number, bottom: number, right: number): Generator<readonly [number, number]> {
      // A narrow query must not build an index by visiting unrelated cells.
      if (top !== 0 || left !== 0 || bottom !== dimensions.rows - 1 || right !== dimensions.columns - 1) {
        for (const [row, col] of storedCellsInRange(tree, top, left, bottom, right, () => budget.charge("maxExpressionSteps", 1))) yield [row, col];
        return;
      }
      function* columns(node: NumericTree<Value>, row: number): Generator<readonly [number, number]> {
        if (!node || !containsColumns(node)) return;
        if (node.kind === "leaf") {if (node.key >= left && node.key <= right) yield [row, node.key];}
        else for (const child of node.children) yield* columns(child, row);
      }
      function* rows(node: CellStore<Value>): Generator<readonly [number, number]> {
        if (!node || !containsRows(node)) return;
        if (node.kind === "leaf") {if (node.key >= top && node.key <= bottom) yield* columns(node.value as NumericTree<Value>, node.key);}
        else for (const child of node.children) yield* rows(child);
      }
      yield* rows(tree);
      for (const bounds of ranges) {
        const firstRow = Math.max(top, bounds.topLeft.row), lastRow = Math.min(bottom, bounds.bottomRight.row);
        const firstCol = Math.max(left, bounds.topLeft.col), lastCol = Math.min(right, bounds.bottomRight.col);
        if (firstRow > lastRow || firstCol > lastCol) continue;
        for (const [row, col] of storedCellsInRange(tree, firstRow, firstCol, lastRow, lastCol, () => budget.charge("maxExpressionSteps", 1))) yield [row, col];
      }
    };
  }
}
export type PreparedNonBlankCellFilter = ReturnType<typeof createNonBlankCellFilter>;
function hasLineBreak(value: unknown) {return typeof value === "string" && /[\r\n]/.test(value);}
