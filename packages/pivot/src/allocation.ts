/** Invocation-scoped accounting only. This capability carries no document,
 * scheduling or publication authority and is never part of a result. */
export interface PivotAllocationBudget {
  readonly reserveCells: (count: number) => void;
}

export function reservePivotCells(budget: PivotAllocationBudget | undefined, count: number): void {
  if (!Number.isSafeInteger(count) || count < 0) throw new RangeError("Invalid Pivot allocation size.");
  budget?.reserveCells(count);
}
