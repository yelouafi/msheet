/**
 * Session-wide ordering for host-scheduled Pivot commands.
 *
 * Commands that affect the same PivotTable are serialized across session
 * facets so every command derives from the previous committed definition.
 * Commands for disjoint PivotTables may still compute independently. The
 * workbook engine owns task lifecycle and cancellation.
 */
export class PivotTableCommandQueue {
  private readonly tails = new Map<string, Promise<void>>();

  constructor(private readonly notify: () => void) {}

  isPending(pivotTableId: string): boolean {
    return this.tails.has(pivotTableId);
  }

  enqueue<T>(
    pivotTableId: string,
    operation: () => Promise<T>,
  ): Promise<T> {
    const previous = this.tails.get(pivotTableId);
    const result = previous
      ? previous.then(operation, operation)
      : operation();
    const tail = result.then(
      () => undefined,
      () => undefined,
    );
    this.tails.set(pivotTableId, tail);
    this.notify();
    void tail.then(() => {
      if (this.tails.get(pivotTableId) === tail) {
        this.tails.delete(pivotTableId);
        this.notify();
      }
    });
    return result;
  }

  enqueueAll<T>(
    pivotTableIds: Iterable<string>,
    operation: () => Promise<T>,
  ): Promise<T> {
    const ids = [...new Set(pivotTableIds)];
    const previous = [...new Set(
      ids.flatMap((pivotTableId) => {
        const tail = this.tails.get(pivotTableId);
        return tail ? [tail] : [];
      }),
    )];
    const result = previous.length > 0
      ? Promise.all(previous).then(operation)
      : operation();
    const tail = result.then(
      () => undefined,
      () => undefined,
    );
    for (const pivotTableId of ids) {
      this.tails.set(pivotTableId, tail);
    }
    if (ids.length > 0) this.notify();
    void tail.then(() => {
      let changed = false;
      for (const pivotTableId of ids) {
        if (this.tails.get(pivotTableId) !== tail) continue;
        this.tails.delete(pivotTableId);
        changed = true;
      }
      if (changed) this.notify();
    });
    return result;
  }
}
