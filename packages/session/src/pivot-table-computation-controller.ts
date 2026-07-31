import type {
  PivotTableRefreshResult,
  PivotTableRefreshTask,
} from "@msheet/workbook";

interface PivotTableComputationTask {
  cancel(): void;
  result: Promise<unknown>;
}

/**
 * Session-owned lifecycle for host-scheduled PivotTable computations.
 *
 * Commands for one PivotTable are serialized so every command derives from
 * the previous committed definition. Different PivotTables may still compute
 * independently.
 */
export class PivotTableComputationController {
  private readonly activeTasks = new Map<string, PivotTableComputationTask>();
  private readonly tails = new Map<string, Promise<void>>();

  constructor(private readonly notify: () => void) {}

  isComputing(pivotTableId: string): boolean {
    return this.activeTasks.has(pivotTableId) || this.tails.has(pivotTableId);
  }

  cancel(pivotTableId: string): boolean {
    const task = this.activeTasks.get(pivotTableId);
    if (!task) return false;
    this.activeTasks.delete(pivotTableId);
    task.cancel();
    this.notify();
    return true;
  }

  async run(
    pivotTableId: string,
    createTask: () => PivotTableRefreshTask,
  ): Promise<PivotTableRefreshResult> {
    const task = createTask();
    this.activeTasks.set(pivotTableId, task);
    this.notify();
    try {
      return await task.result;
    } finally {
      if (this.activeTasks.get(pivotTableId) === task) {
        this.activeTasks.delete(pivotTableId);
        this.notify();
      }
    }
  }

  async runAll<T>(
    pivotTableIds: Iterable<string>,
    createTask: () => { cancel(): void; result: Promise<T> },
  ): Promise<T> {
    const ids = [...new Set(pivotTableIds)];
    const task = createTask();
    for (const pivotTableId of ids) {
      this.activeTasks.set(pivotTableId, task);
    }
    this.notify();
    try {
      return await task.result;
    } finally {
      let changed = false;
      for (const pivotTableId of ids) {
        if (this.activeTasks.get(pivotTableId) !== task) continue;
        this.activeTasks.delete(pivotTableId);
        changed = true;
      }
      if (changed) this.notify();
    }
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
    if (!this.activeTasks.has(pivotTableId)) this.notify();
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
    if (ids.some((pivotTableId) => !this.activeTasks.has(pivotTableId))) {
      this.notify();
    }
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
