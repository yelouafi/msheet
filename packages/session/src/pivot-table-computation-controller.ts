import type {
  PivotTableRefreshResult,
  PivotTableRefreshTask,
} from "@msheet/workbook";

/**
 * Session-owned lifecycle for host-scheduled PivotTable computations.
 *
 * Commands for one PivotTable are serialized so every command derives from
 * the previous committed definition. Different PivotTables may still compute
 * independently.
 */
export class PivotTableComputationController {
  private readonly activeTasks = new Map<string, PivotTableRefreshTask>();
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
}
