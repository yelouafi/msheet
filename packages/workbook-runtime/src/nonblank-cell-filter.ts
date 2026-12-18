import {readAuthoredFormat, type AuthoredFormatSource} from "./features/authored-format-base";
import type {GeneratedCell} from "./model/generated-sheet";
import type {CellFormat, CellRange} from "@msheet/core/types";
import {isCoordInBounds, normalizeBounds} from "@msheet/core/bounds";
import {storedCellsInRange, storedCellsMatching, type CellStore} from "./internal/cell-store";
import {ownData, type Immutable} from "./internal/owned-data";
import type {readCandidateCell} from "./features/candidate-cell";
import type {CalculationBudget} from "./model/calculation-limits";
import type {CellData} from "./model/cell";
import {objectField, type CellFieldReader} from "./internal/cell-field";

/** A union of authored formatting, multiline text and explicit local ranges.
 * Effective conditional formatting remains a separate semantic read. */
export interface WorkbookNonBlankCellFilter {
  readonly formatFields?: readonly (keyof CellFormat)[];
  readonly multilineText?: boolean;
  readonly richText?: boolean;
  readonly multilineDisplayFormat?: boolean;
  readonly includeRanges?: readonly CellRange[];
}
interface MatchCache {subtrees: WeakMap<object, boolean>}
// Values are booleans only: cached queries never retain workbook trees. Bound the
// query-policy cache too; immutable unchanged subtrees can skip repeated scans.
const caches = new Map<string, readonly MatchCache[]>();
function queryCaches(key: string) {
  let result = caches.get(key);
  if (!result) {
    if (caches.size >= 16) caches.delete(caches.keys().next().value!);
    result = Array.from({length: 3}, () => ({subtrees: new WeakMap<object, boolean>()}));
    caches.set(key, result);
  }
  return result;
}

export function createNonBlankCellFilter(source: Parameters<typeof readCandidateCell>[0] & Pick<AuthoredFormatSource, "rowFormats" | "columnFormats">, filter: WorkbookNonBlankCellFilter, budget: CalculationBudget, dimensions: {readonly rows: number; readonly columns: number}) {
  const fields = filter.formatFields ?? [], ranges = (filter.includeRanges ?? []).map(normalizeBounds);
  if (!Array.isArray(fields) || fields.some(field => typeof field !== "string")) throw new TypeError("Expected formatting field names.");
  budget.charge("maxExpressionSteps", fields.length + ranges.length);
  const retained = queryCaches(JSON.stringify([[...new Set(fields)].sort(), !!filter.multilineText, !!filter.multilineDisplayFormat, !!filter.richText]));
  const paths = ownData({format: ["format"], displayFormat: ["format", "displayFormat"], contentKind: ["content", "kind"], contentValue: ["content", "value"], contentRuns: ["content", "runs"], value: ["value"], fields: fields.map(field => ["format", field])});
  const formatMatches = (format: Readonly<CellFormat> | undefined) => {
    if (!format) return false;
    budget.charge("maxExpressionSteps", fields.length);
    return fields.some((field: keyof CellFormat) => Object.hasOwn(format, field) && format[field] !== undefined)
      || !!filter.multilineDisplayFormat && hasLineBreak(format.displayFormat);
  };
  const formatFieldsMatch = (read: CellFieldReader) => {
    if (read(paths.format) !== objectField) return false;
    budget.charge("maxExpressionSteps", fields.length);
    return paths.fields.some(path => read(path) !== undefined)
      || !!filter.multilineDisplayFormat && hasLineBreak(read(paths.displayFormat));
  };
  const iterators = [
    iterator(source.cells, value => {
      if (formatMatches(value.format)) return true;
      if (!filter.richText && !filter.multilineText) return false;
      const content = value.content;
      if (content?.kind !== "literal" || typeof content.value !== "string") return false;
      return !!filter.richText && content.runs !== undefined
        || !!filter.multilineText && hasLineBreak(content.value);
    }, retained[0], read => {
      if (formatFieldsMatch(read)) return true;
      if (!filter.richText && !filter.multilineText) return false;
      if (read(paths.contentKind) !== "literal") return false;
      const value = read(paths.contentValue);
      if (typeof value !== "string") return false;
      return !!filter.richText && read(paths.contentRuns) === objectField
        || !!filter.multilineText && hasLineBreak(value);
    }),
    iterator(source.calculated, value => !!filter.multilineText && hasLineBreak(value.value), retained[1], read => !!filter.multilineText && hasLineBreak(read(paths.value))),
    iterator<GeneratedCell>(source.generated?.cells ?? null, value => !!filter.multilineText && hasLineBreak(value.value)
      || formatMatches(value.displayFormat === undefined ? undefined : {displayFormat: value.displayFormat}), retained[2]),
  ];
  return {
    cells: function* (layer: number, top: number, left: number, bottom: number, right: number) {
      yield* iterators[layer](top, left, bottom, right);
      // Walk stored cells only in matching axis coverage. The final predicate
      // excludes record masks; calculated/generated cells can fall through too.
      const scan = function* (first: number, last: number, l: number, r: number) {
        if (first > last || l > r) return;
        const tree = layer === 0 ? source.cells : layer === 1 ? source.calculated : source.generated?.cells ?? null;
        for (const [row, col] of storedCellsInRange<unknown>(tree, first, l, last, r, () => budget.charge("maxExpressionSteps", 1))) yield [row, col] as const;
      };
      let nextRow = top;
      const columns = function* (first: number, last: number) {
        if (first > last) return;
        for (const run of source.columnFormats ?? []) {
          budget.charge("maxExpressionSteps", 1);
          if (formatMatches(run.format)) yield* scan(first, last, Math.max(left, run.start), Math.min(right, run.end));
        }
      };
      for (const run of source.rowFormats ?? []) {
        budget.charge("maxExpressionSteps", 1);
        if (run.end < top) continue;
        if (run.start > bottom) break;
        yield* columns(nextRow, Math.min(bottom, run.start - 1));
        if (formatMatches(run.format)) yield* scan(Math.max(top, run.start), Math.min(bottom, run.end), left, right);
        nextRow = Math.min(bottom, run.end) + 1;
      }
      yield* columns(nextRow, bottom);
    },
    matches: (row: number, col: number, cell: CellData) => formatMatches(readAuthoredFormat(source, row, col))
      || fields.includes("displayFormat") && cell.format?.displayFormat !== undefined
      || !!filter.multilineDisplayFormat && hasLineBreak(cell.format?.displayFormat)
      || !!filter.richText && cell.richText !== undefined
      || !!filter.multilineText && hasLineBreak(cell.value)
      || ranges.some(bounds => isCoordInBounds(bounds, {row, col})),
  };

  function iterator<Value>(tree: CellStore<Value>, matches: (value: Immutable<Value>) => boolean, cache: MatchCache, matchesFields?: (read: CellFieldReader) => boolean) {
    return function* (top: number, left: number, bottom: number, right: number): Generator<readonly [number, number]> {
      // A narrow query must not build an index by visiting unrelated cells.
      if (top !== 0 || left !== 0 || bottom !== dimensions.rows - 1 || right !== dimensions.columns - 1) {
        for (const [row, col, value] of storedCellsInRange(tree, top, left, bottom, right, () => budget.charge("maxExpressionSteps", 1)))
          if (matches(value) || ranges.some(bounds => isCoordInBounds(bounds, {row, col}))) yield [row, col];
        return;
      }
      yield* storedCellsMatching(tree, matches, cache.subtrees, () => budget.charge("maxExpressionSteps", 1), matchesFields);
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
