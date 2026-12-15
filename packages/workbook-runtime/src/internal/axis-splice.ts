import {MAX_ROWS, MAX_COLS} from "@msheet/core/cell-address";

/** Coordinate-only capability for one contained rectangular owner. */
export interface AxisProjection {
  readonly kind: "insert" | "delete";
  readonly size: number;
  readonly index: number;
  readonly count: number;
  readonly nextSize: number;
  mapIndex(value: number): number | null;
  mapInterval(start: number, end: number): readonly [number, number] | null;
  mapReferenceInterval(start: number, end: number): readonly [number, number] | null;
}

/** One insertion/deletion within a fixed worksheet axis. Removed cells and
 * insertion overflow have no destination; vacated slots remain blank. Each
 * durable owner decides whether losing any of its coordinates is permitted. */
export class AxisSplice implements AxisProjection {
  readonly nextSize: number;

  constructor(readonly kind: "insert" | "delete", readonly size: number,
    readonly index: number, readonly count: number) {
    if ((kind !== "insert" && kind !== "delete")
      || !Number.isSafeInteger(size) || size < 1
      || !Number.isSafeInteger(index) || index < 0 || index >= size
      || !Number.isSafeInteger(count) || count < 1
      || count > Number.MAX_SAFE_INTEGER - index)
      throw new TypeError("Invalid worksheet axis splice.");
    this.nextSize = size;
    Object.freeze(this);
  }

  mapIndex(value: number): number | null {
    this.assertIndex(value);
    if (value < this.index) return value;
    if (this.kind === "insert") return value < this.size - this.count ? value + this.count : null;
    return value < this.index + this.count ? null : value - this.count;
  }

  /** Inclusive coverage: insertion strictly inside expands coverage; insertion
   * at its leading boundary moves it. Deletion keeps all surviving members. */
  mapInterval(start: number, end: number): readonly [number, number] | null {
    this.assertIndex(start); this.assertIndex(end);
    return this.mapReferenceInterval(start, end);
  }

  /** Formula references may extend beyond the materialized worksheet grid. */
  mapReferenceInterval(start: number, end: number): readonly [number, number] | null {
    if (![start, end].every(n => Number.isSafeInteger(n) && n >= 0 && n < Number.MAX_SAFE_INTEGER))
      throw new TypeError("Invalid reference interval.");
    if (start > end) throw new TypeError("Expected an ordered axis interval.");
    if (this.kind === "insert") {
      const prefixEnd = Math.min(end, this.index - 1);
      const suffixStart = Math.max(start, this.index), suffixEnd = Math.min(end, this.size - this.count - 1);
      const prefix = start <= prefixEnd, suffix = suffixStart <= suffixEnd;
      if (!prefix && !suffix) return null;
      return Object.freeze([prefix ? start : suffixStart + this.count,
        suffix ? suffixEnd + this.count : prefixEnd]);
    }
    const limit = this.index + this.count;
    if (start >= this.index && end < limit) return null;
    const first = start < this.index ? start : start >= limit ? start - this.count : this.index;
    const last = end < this.index ? end : end >= limit ? end - this.count : this.index - 1;
    return Object.freeze([first, last]);
  }

  private assertIndex(value: number) {
    if (!Number.isSafeInteger(value) || value < 0 || value >= this.size)
      throw new TypeError("Coordinate outside the original worksheet axis.");
  }
}

/** Whole-axis references occupy worksheet space, independently of the sparse
 * materialized grid. Physical owners and partial-cell shifts keep their bounds. */
export function referenceAxisSplice(splice: AxisSplice, axis: "row" | "col"): AxisSplice {
  return new AxisSplice(splice.kind, axis === "row" ? MAX_ROWS : MAX_COLS, splice.index, splice.count);
}
