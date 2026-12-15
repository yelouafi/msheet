type Coordinate = { readonly row: number; readonly col: number };
type Range = { readonly start: Coordinate; readonly end: Coordinate };

/** Fixed-grid lane transform. Owner validation must reject occupied insertion
 * overflow and partially intersecting owners that cannot remain rectangular. */
export class CellShift {
  constructor(readonly kind: "insert" | "delete", readonly axis: "row" | "col",
    readonly size: number, readonly index: number, readonly count: number,
    readonly orthogonalStart: number, readonly orthogonalEnd: number) {
    if ((kind !== "insert" && kind !== "delete") || (axis !== "row" && axis !== "col")
      || ![size, index, count, orthogonalStart, orthogonalEnd].every(Number.isSafeInteger)
      || size < 1 || index < 0 || index >= size || count < 1 || count > size - index
      || orthogonalStart < 0 || orthogonalEnd < orthogonalStart)
      throw new TypeError("Invalid worksheet cell shift.");
    Object.freeze(this);
  }

  /** Boundaries shared by host partitioning and formula endpoint proofs. */
  criticalCoordinates(): {readonly row: readonly number[]; readonly col: readonly number[]} {
    const along = [this.index, this.kind === "delete" ? this.index + this.count : this.size - this.count];
    const across = [this.orthogonalStart, this.orthogonalEnd + 1];
    return this.axis === "row" ? {row: along, col: across} : {row: across, col: along};
  }

  private mapIndex(value: number): number | null {
    if (value < this.index) return value;
    if (this.kind === "delete") return value < this.index + this.count ? null : value - this.count;
    return value >= this.size - this.count ? null : value + this.count;
  }

  mapCoordinate(value: Coordinate): Coordinate | null {
    this.validateCoordinate(value);
    const other = this.axis === "row" ? "col" : "row";
    if (value[other] < this.orthogonalStart || value[other] > this.orthogonalEnd) return {...value};
    const mapped = this.mapIndex(value[this.axis]);
    return mapped === null ? null : {...value, [this.axis]: mapped};
  }

  laneRelation(range: Range): "outside" | "contained" | "partial" {
    this.validateCoordinate(range.start); this.validateCoordinate(range.end);
    const other = this.axis === "row" ? "col" : "row";
    const first = Math.min(range.start[other], range.end[other]);
    const last = Math.max(range.start[other], range.end[other]);
    if (last < this.orthogonalStart || first > this.orthogonalEnd) return "outside";
    return first >= this.orthogonalStart && last <= this.orthogonalEnd ? "contained" : "partial";
  }

  affects(range: Range): boolean {
    return this.laneRelation(range) !== "outside" && Math.max(range.start[this.axis], range.end[this.axis]) >= this.index;
  }

  /** Compatibility coverage: partially intersecting ranges retain the bounding
   * rectangle of unchanged and shifted members. Endpoint direction is retained.
   * References beyond the materialized axis follow the existing fixed-grid
   * semantics: insertion drops overflow, deletion shifts surviving references. */
  mapRange(range: Range): Range | null {
    const relation = this.laneRelation(range);
    if (relation === "outside") return {start: {...range.start}, end: {...range.end}};
    const forward = range.start[this.axis] <= range.end[this.axis];
    const first = Math.min(range.start[this.axis], range.end[this.axis]);
    const last = Math.max(range.start[this.axis], range.end[this.axis]);
    let low: number | null, high: number | null;
    if (this.kind === "insert") {
      // Surviving source intervals are [0,index) and [index,size-count).
      const lastSurvivor = Math.min(last, Math.max(this.index, this.size - this.count) - 1);
      low = first > lastSurvivor ? null : this.mapIndex(first);
      high = low === null ? null : this.mapIndex(lastSurvivor);
    } else {
      const limit = this.index + this.count;
      low = first < this.index ? first : Math.max(first, limit) <= last ? Math.max(first, limit) - this.count : null;
      high = last >= limit ? last - this.count : Math.min(last, this.index - 1) >= first ? Math.min(last, this.index - 1) : null;
    }
    if (relation === "partial") {
      low = Math.min(first, low ?? first); high = Math.max(last, high ?? last);
    }
    if (low === null || high === null) return null;
    return {start: {...range.start, [this.axis]: forward ? low : high}, end: {...range.end, [this.axis]: forward ? high : low}};
  }

  private validateCoordinate(value: Coordinate) {
    if (![value.row, value.col].every(n => Number.isSafeInteger(n) && n >= 0))
      throw new TypeError("Invalid cell shift coordinate.");
  }
}
