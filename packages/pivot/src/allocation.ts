/** Invocation-scoped accounting only. This capability carries no document,
 * scheduling or publication authority and is never part of a result. */
export interface PivotAllocationBudget {
  readonly reserveCells: (count: number) => void;
}

export function reservePivotCells(budget: PivotAllocationBudget | undefined, count: number): void {
  if (!Number.isSafeInteger(count) || count < 0) throw new RangeError("Invalid Pivot allocation size.");
  budget?.reserveCells(count);
}

export class PivotAllocationLimitError extends Error {
  constructor() {
    super("Pivot allocation limit exceeded.");
    this.name = "PivotAllocationLimitError";
  }
}

export function validatePivotAllocationLimit(limit: number | undefined): void {
  if (limit !== undefined && (!Number.isSafeInteger(limit) || limit < 0))
    throw new RangeError("Pivot allocation limit must be a nonnegative safe integer.");
}

/** Serializable limits enter executors; this private counter never enters output. */
export function createPivotAllocationTracker(limit?: number) {
  validatePivotAllocationLimit(limit);
  let used = 0, failed = false;
  const allocation: PivotAllocationBudget = Object.freeze({reserveCells(count: number) {
    if (!Number.isSafeInteger(count) || count < 0) throw new RangeError("Invalid Pivot allocation size.");
    if (failed || count > (limit ?? Number.MAX_SAFE_INTEGER) - used) {
      failed = true;
      throw new PivotAllocationLimitError();
    }
    used += count;
  }});
  return Object.freeze({allocation, get used() {return used;}});
}
