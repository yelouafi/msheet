import type {AxisFormatRun, CellFormat} from "./types";
import type {DeepReadonly} from "./readonly";

type Run = DeepReadonly<AxisFormatRun>;

/** Sorted disjoint runs permit lookup without expanding worksheet coordinates. */
export function findAxisFormat(runs: readonly Run[] | undefined, index: number): DeepReadonly<CellFormat> | undefined {
  let low = 0, high = (runs?.length ?? 0) - 1;
  while (low <= high) {
    const middle = low + Math.floor((high - low) / 2), run = runs![middle];
    if (index < run.start) high = middle - 1;
    else if (index > run.end) low = middle + 1;
    else return run.format;
  }
  return undefined;
}

/** R1 is whole-format replacement. A value/note/link alone does not mask axes. */
export function resolveAuthoredCellFormat(recordFormat: DeepReadonly<CellFormat> | undefined,
  rowRuns: readonly Run[] | undefined, columnRuns: readonly Run[] | undefined, row: number, col: number): DeepReadonly<CellFormat> | undefined {
  return recordFormat ?? findAxisFormat(rowRuns, row) ?? findAxisFormat(columnRuns, col);
}

/** Deep equality of bounded plain format data, independent of property order. */
export function axisFormatsEqual(left: DeepReadonly<CellFormat>, right: DeepReadonly<CellFormat>): boolean {
  function equal(a: unknown, b: unknown): boolean {
    if (a === b) return true;
    if (!a || !b || typeof a !== "object" || typeof b !== "object") return false;
    const entries = Object.entries(a), other = b as Record<string, unknown>;
    return entries.length === Object.keys(b).length && entries.every(([key, value]) => Object.prototype.hasOwnProperty.call(other, key) && equal(value, other[key]));
  }
  return equal(left, right);
}

/** Canonical deep key for normalised authored formats, including theme colours. */
export function axisFormatKey(format: DeepReadonly<CellFormat>): string {
  function sorted(value: unknown): unknown {
    if (Array.isArray(value)) return value.map(sorted);
    if (!value || typeof value !== "object") return value;
    return Object.fromEntries(Object.keys(value).sort().map(key => [key, sorted((value as Record<string, unknown>)[key])]));
  }
  return JSON.stringify(sorted(format));
}

/** Build canonical runs from ordered, disjoint segments in linear time. The
 * document decoder validates rather than calling this coalescing builder.
 * Empty coverage is absent metadata, never an empty run array. */
function buildRuns(segments: readonly Run[]): Run[] | undefined {
  const runs: Run[] = [];
  for (const segment of segments) {
    const previous = runs[runs.length - 1];
    if (!Number.isSafeInteger(segment.start) || !Number.isSafeInteger(segment.end) || segment.start < 0
      || segment.start > segment.end || previous && previous.end >= segment.start)
      throw new TypeError("Expected ordered disjoint axis formats.");
    if (previous && previous.end + 1 === segment.start && axisFormatsEqual(previous.format, segment.format))
      runs[runs.length - 1] = {...previous, end: segment.end};
    else runs.push({...segment});
  }
  return runs.length ? runs : undefined;
}

/** Rows may explicitly author the default format, masking styled columns. */
export function buildRowFormatRuns(segments: readonly Run[]): Run[] | undefined {
  return buildRuns(segments);
}
/** Columns have no explicit-default spelling: default coverage is absent. */
export function buildColumnFormatRuns(segments: readonly Run[]): Run[] | undefined {
  if (segments.some(segment => !Object.keys(segment.format).length))
    throw new TypeError("Expected non-empty column formats.");
  return buildRuns(segments);
}
