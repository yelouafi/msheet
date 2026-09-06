/** One validated insertion/deletion in a finite worksheet axis. This is a
 * coordinate transform only: each owner decides what a removed range means. */
export class AxisSplice {
  readonly nextSize: number;

  constructor(readonly kind: "insert" | "delete", readonly size: number,
    readonly index: number, readonly count: number) {
    if ((kind !== "insert" && kind !== "delete")
      || !Number.isSafeInteger(size) || size < 1
      || !Number.isSafeInteger(index) || index < 0 || index > size
      || !Number.isSafeInteger(count) || count < 1
      || (kind === "insert" ? count > Number.MAX_SAFE_INTEGER - size : count > size - index || count >= size))
      throw new TypeError("Invalid worksheet axis splice.");
    this.nextSize = size + (kind === "insert" ? count : -count);
    Object.freeze(this);
  }

  mapIndex(value: number): number | null {
    this.assertIndex(value);
    if (value < this.index) return value;
    if (this.kind === "insert") return value + this.count;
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
      if (end >= this.index && end >= Number.MAX_SAFE_INTEGER - this.count) return null;
      return Object.freeze([
        start >= this.index ? start + this.count : start,
        end >= this.index ? end + this.count : end,
      ]);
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
